using System.Globalization;
using System.Text.RegularExpressions;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

using OpenXml.Wrappers.Word;

namespace E2e4.Office.Reflow.Word;

/// <summary>
/// Fills in the results of a Word document's layout-dependent fields in the body, footnotes, endnotes and text boxes (<c>PAGEREF</c>,
/// including the page numbers of a table of contents, <c>PAGE</c>, <c>NUMPAGES</c> and <c>SECTIONPAGES</c>) from where Microsoft's
/// renderer puts things, <c>STYLEREF</c> in the body from the document's structure, and <c>INDEX</c> from the pages of the document's
/// <c>XE</c> fields (<see cref="WordIndex"/>).
/// </summary>
/// <remarks>
/// <para>
/// The renderer behind Graph's PDF conversion recalculates fields in headers and footers but prints the stored result of every field in
/// the body (<c>docs/spike-graph-pdf-fields.md</c>). So each pass converts a marked copy of the document: a 1-point marker at the start of
/// each bookmark a <c>PAGEREF</c> points to, a marker as the result of each <c>PAGE</c> field (and <c>PAGEREF \p</c>), and, when sections
/// matter, a marker at the start of each section. The page each marker lands on gives the results, which are written into the clean
/// document. Passes repeat until a conversion confirms every result. Writing a longer number can move later text to another page, so two
/// conversions are usual.
/// </para>
/// <para>
/// Page numbers follow each section's numbering, as Word's do: a section that restarts its numbering (<c>w:pgNumType w:start</c>) counts
/// from there, and <c>PAGE</c> and <c>PAGEREF</c> take the section's number format unless the field has its own <c>\*</c> switch.
/// <c>NUMPAGES</c> and <c>SECTIONPAGES</c> count pages.
/// </para>
/// </remarks>
public sealed partial class WordReflower
{
    private enum Kind
    {
        //The page of a bookmark (PAGEREF), numbered in the bookmark's section.
        PageOfBookmark,

        //The page of the field itself (PAGE), numbered in the field's section.
        PageOfField,

        //"above", "below" or "on page n" (PAGEREF \p): Marker is the field's, OtherMarker the bookmark's.
        RelativePageOfBookmark,

        PageCount,
        SectionPageCount,

        //A result that does not depend on the layout (STYLEREF in the body), worked out when marking.
        Fixed,

        //An XE field: Marker is beside it, or at the start of its \r bookmark, with OtherMarker at the bookmark's end.
        IndexEntry,

        //An INDEX field, built from the IndexEntry targets.
        Index,
    }

    //Section is the section the number belongs to: the field's for PAGE and SECTIONPAGES, the bookmark's for PAGEREF.
    private sealed record Target(int FieldIndex, Kind Kind, string Code, string? Marker = null, int Section = 0, string? OtherMarker = null,
        bool BookmarkBefore = false, string? Value = null, IndexScope? Scope = null, string? Chapter = null);

    //What an INDEX takes from where things are in the document: the XE fields within its \b bookmark (null for all), and each XE field's
    //chapter number from its \s SEQ field (null without \s), joined to the page number by \d.
    private sealed record IndexScope(HashSet<int>? Included, Dictionary<int, string>? Chapters, string Separator);

    //The body's paragraphs, for STYLEREF: where each starts, its style and text, and their list numbers.
    private sealed class BodyParagraphs
    {
        public BodyParagraphs(WordprocessingDocumentWrapper wrapper)
        {
            List<ParagraphWrapper> paragraphs = [.. wrapper.Paragraphs];
            Starts = [.. paragraphs.Select(p => p.Range.Start)];
            Styles = [.. paragraphs.Select(p => p.Style ?? string.Empty)];
            Texts = [.. paragraphs.Select(p => p.Range.Text)];
            Numbers = new ParagraphNumbers(paragraphs);
        }

        public List<int> Starts { get; }

        public List<string> Styles { get; }

        public List<string> Texts { get; }

        public ParagraphNumbers Numbers { get; }

        //The paragraph a position is in.
        public int At(int position)
        {
            return Starts.FindLastIndex(start => start <= position);
        }

        //The chapter number at a position: the list number (without words, such as "2" for "Chapter 2") of the nearest heading of the
        //level before it; null when there is none, or it has no number.
        public string? ChapterAt(int position, int level)
        {
            for (int i = At(position); i >= 0; i--)
            {
                if (HeadingLevel(i) == level)
                {
                    string number = Numbers.Number(i, 'n', -1, true);
                    return number.Length == 0 ? null : number;
                }
            }
            return null;
        }

        //The heading level of a paragraph: n for the built-in "Heading n" styles, 0 for any other.
        public int HeadingLevel(int index)
        {
            string style = Styles[index].Replace(" ", string.Empty, StringComparison.Ordinal);
            return style.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) && int.TryParse(style.AsSpan(7), NumberStyles.Integer, CultureInfo.InvariantCulture, out int level)
                ? level
                : 0;
        }
    }

    //A section's page numbering: the number it restarts at (null to carry on), its format as a \* switch, and whether it starts on the
    //same page as the one before (a continuous break).
    //ChapterLevel is the heading level whose number goes before each page number (w:chapStyle), joined by ChapterSeparator (w:chapSep).
    private sealed record SectionInfo(int? Start, string? Format, bool Continuous, int? ChapterLevel = null, string ChapterSeparator = "-");

    //What the marking pass found: the targets, each section's numbering, and the section markers (empty when one section, or when
    //sections do not matter).
    private sealed record Plan(List<Target> Targets, List<SectionInfo> Sections, List<string> SectionMarkers);

    private readonly IReflowService _converter;
    private readonly int _maximumPasses;

    /// <summary>Creates a reflower that converts through <paramref name="converter"/>.</summary>
    /// <param name="converter">The PDF converter, usually <see cref="Graph.GraphConverter"/>.</param>
    /// <param name="maximumPasses">The most conversions to make before giving up on the results settling.</param>
    public WordReflower(IReflowService converter, int maximumPasses = 4)
    {
        ArgumentNullException.ThrowIfNull(converter);
        ArgumentOutOfRangeException.ThrowIfLessThan(maximumPasses, 1);
        _converter = converter;
        _maximumPasses = maximumPasses;
    }

    /// <summary>
    /// Fills in the results of the document's layout-dependent fields.
    /// </summary>
    /// <param name="document">The <c>.docx</c> bytes.</param>
    /// <param name="fileName">The file name to convert under; it must end in <c>.docx</c>.</param>
    /// <param name="cancellationToken">Cancels the work between conversions.</param>
    /// <exception cref="ReflowException">A conversion failed.</exception>
    public async Task<WordReflowResult> ReflowAsync(byte[] document, string fileName, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(fileName);

        List<string> warnings = [];
        byte[] current = document;
        for (int pass = 1; pass <= _maximumPasses; pass++)
        {
            //Problems are reported once, from the first pass; later passes see the same document apart from the results.
            List<string>? report = pass == 1 ? warnings : null;
            (byte[] marked, Plan plan) = pass == 1 ? MarkInput(current, report) : Mark(current, report);
            if (plan.Targets.Count == 0)
            {
                return new WordReflowResult(current, pass - 1, true, warnings);
            }
            if (plan.Targets.All(t => t.Kind == Kind.Fixed))
            {
                //Nothing depends on the layout, so there is nothing to convert.
                (byte[] fixedUp, _) = Apply(current, plan.Targets.ToDictionary(t => t.FieldIndex, t => t.Value!), [], report);
                return new WordReflowResult(fixedUp, pass - 1, true, warnings);
            }

            byte[] pdf = await _converter.ToPdfAsync(marked, fileName, cancellationToken).ConfigureAwait(false);
            (Dictionary<int, string> results, Dictionary<int, List<IndexLine>> indexes) = Measure(plan, PdfPages.ReadTexts(pdf), report);
            (byte[] updated, bool changed) = Apply(current, results, indexes, report);
            if (!changed)
            {
                return new WordReflowResult(current, pass, true, warnings);
            }
            current = updated;
        }
        return new WordReflowResult(current, _maximumPasses, false, warnings);
    }

    [GeneratedRegex(@"^\s*PAGEREF\s+(?<name>[^\s\\]+)", RegexOptions.IgnoreCase)]
    private static partial Regex PageRefPattern();

    [GeneratedRegex(@"\\p\b", RegexOptions.IgnoreCase)]
    private static partial Regex RelativePositionSwitch();

    [GeneratedRegex(@"^\s*STYLEREF\s+(?:""(?<style>[^""]*)""|(?<style>[^\s\\]+))", RegexOptions.IgnoreCase)]
    private static partial Regex StyleRefPattern();

    [GeneratedRegex(@"\\(?<name>[A-Za-z])")]
    private static partial Regex FieldSwitch();

    private static string MarkerFor(int number)
    {
        return string.Format(CultureInfo.InvariantCulture, "QZ{0:D4}ZQ", number);
    }

    private static string SectionMarkerFor(int section)
    {
        return string.Format(CultureInfo.InvariantCulture, "QS{0:D4}SQ", section);
    }

    private static string EndMarkerFor(int number)
    {
        return string.Format(CultureInfo.InvariantCulture, "QE{0:D4}EQ", number);
    }

    //A 1-point run holding a marker, for where the wrapper's ranges cannot reach (beside an XE field, in any story).
    private static Run MarkerRun(string marker)
    {
        return new Run(new RunProperties(new FontSize { Val = "2" }), new Text(marker));
    }

    //Paragraph by paragraph: listing the fields of a note's whole range throws in E2e4.OpenXml.Wrappers 1.9.0 (NullReferenceException in
    //GetElements), while each paragraph's range works. https://github.com/th3snark/E2e4.OpenXml.Wrappers/issues/88
    private static IEnumerable<FieldWrapper> NoteFields(RangeWrapper note)
    {
        return note.Paragraphs.SelectMany(p => p.Range.Fields);
    }

    /// <summary>
    /// The fields whose results are filled in, in an order that does not change between passes: the body's (with text boxes), then each
    /// footnote's, then each endnote's. With each, the position in the body that decides its section: its own, or that of its note's
    /// reference mark. Fields in the legacy (VML) copy of a text box that Word saves beside the modern one are left out: that copy is
    /// never drawn.
    /// </summary>
    private static List<(FieldWrapper Field, int Anchor)> FieldsOf(WordprocessingDocumentWrapper wrapper)
    {
        List<(FieldWrapper Field, int Anchor)> fields =
            [.. wrapper.Fields.Where(f => !f.Range.StartElement.Ancestors<AlternateContentFallback>().Any()).Select(f => (f, f.Range.Start))];
        foreach (FootnoteWrapper note in wrapper.Footnotes)
        {
            int anchor = note.Reference.Start;
            fields.AddRange(NoteFields(note.Range).Select(f => (f, anchor)));
        }
        foreach (EndnoteWrapper note in wrapper.Endnotes)
        {
            int anchor = note.Reference.Start;
            fields.AddRange(NoteFields(note.Range).Select(f => (f, anchor)));
        }
        return fields;
    }

    //The first pass is the one that opens the caller's bytes, so it is where a file that is not a Word document shows up. That is the
    //caller's mistake, not a passing failure, so it becomes a ReflowException (which a host does not retry).
    private static (byte[] Marked, Plan Plan) MarkInput(byte[] document, List<string>? warnings)
    {
        try
        {
            return Mark(document, warnings);
        }
        catch (Exception e) when (e is FileFormatException or InvalidDataException or DocumentFormat.OpenXml.Packaging.OpenXmlPackageException)
        {
            throw new ReflowException("The file could not be opened as a Word document: " + e.Message, e);
        }
    }

    //Opens a copy of the bytes for editing. The wrapper saves to the stream when it is disposed.
    private static MemoryStream OpenCopy(byte[] bytes)
    {
        MemoryStream stream = new();
        stream.Write(bytes);
        stream.Position = 0;
        return stream;
    }

    private static (byte[] Marked, Plan Plan) Mark(byte[] document, List<string>? warnings)
    {
        using MemoryStream stream = OpenCopy(document);
        List<Target> targets = [];
        List<string> sectionMarkers = [];
        List<SectionInfo> sections;
        using (WordprocessingDocumentWrapper wrapper = WordprocessingDocumentWrapper.Open(stream, true))
        {
            sections = SectionsOf(wrapper, warnings);

            //Table-of-contents entries point at hidden _Toc bookmarks.
            wrapper.Bookmarks.ShowHidden = true;
            List<(FieldWrapper Field, int Anchor)> fields = FieldsOf(wrapper);
            List<int> sectionStarts = [.. wrapper.Sections.Select(s => s.Range.Start)];
            int SectionAt(int position) => Math.Max(sectionStarts.FindLastIndex(start => start <= position), 0);
            BodyParagraphs? paragraphs = null;
            Dictionary<string, string> bookmarkMarkers = new(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, string> bookmarkEndMarkers = new(StringComparer.OrdinalIgnoreCase);
            //XE fields matter only to an INDEX; without one they are not marked.
            bool indexed = fields.Any(f => f.Field.Type == FieldType.Index);
            //Every position is read before anything is marked, so that markers do not move what is measured: the loop below only records
            //the changes, which are made after it.
            List<Action> edits = [];
            bool chapterless = false;
            string? ChapterOf(int position, int section)
            {
                if (section >= sections.Count || sections[section].ChapterLevel is not int level)
                {
                    return null;
                }
                paragraphs ??= new BodyParagraphs(wrapper);
                string? chapter = paragraphs.ChapterAt(position, level);
                if (chapter == null && !chapterless)
                {
                    chapterless = true;
                    warnings?.Add(string.Format(CultureInfo.InvariantCulture,
                        "Page numbers in section {0} include the chapter number, but no numbered Heading {1} comes before some of them; those have none.",
                        section + 1, level));
                }
                return chapter;
            }

            void MarkResult(FieldWrapper field, string marker)
            {
                edits.Add(() =>
                {
                    field.Result.Text = marker;
                    field.Result.Font.Size = 1;
                });
            }
            string BookmarkMarker(string name)
            {
                if (!bookmarkMarkers.TryGetValue(name, out string? marker))
                {
                    marker = MarkerFor(bookmarkMarkers.Count + 1);
                    bookmarkMarkers[name] = marker;
                }
                return marker;
            }

            for (int i = 0; i < fields.Count; i++)
            {
                (FieldWrapper field, int anchor) = fields[i];
                string code = field.Code.Text;
                switch (field.Type)
                {
                    case FieldType.PageRef:
                        (string? name, bool relative) = BookmarkOf(field, warnings);
                        if (name == null)
                        {
                            break;
                        }
                        if (!wrapper.Bookmarks.Exists(name))
                        {
                            warnings?.Add(string.Format(CultureInfo.InvariantCulture, "PAGEREF {0}: there is no bookmark of that name.", name));
                            break;
                        }
                        int bookmarkStart = wrapper.Bookmarks[name].Range.Start;
                        if (relative)
                        {
                            string fieldMarker = MarkerFor(1000 + i);
                            MarkResult(field, fieldMarker);
                            targets.Add(new Target(i, Kind.RelativePageOfBookmark, code, fieldMarker, SectionAt(bookmarkStart), BookmarkMarker(name),
                                BookmarkBefore: bookmarkStart < anchor, Chapter: ChapterOf(bookmarkStart, SectionAt(bookmarkStart))));
                        }
                        else
                        {
                            targets.Add(new Target(i, Kind.PageOfBookmark, code, BookmarkMarker(name), SectionAt(bookmarkStart),
                                Chapter: ChapterOf(bookmarkStart, SectionAt(bookmarkStart))));
                        }
                        break;
                    case FieldType.Page:
                        string pageMarker = MarkerFor(1000 + i);
                        MarkResult(field, pageMarker);
                        targets.Add(new Target(i, Kind.PageOfField, code, pageMarker, SectionAt(anchor), Chapter: ChapterOf(anchor, SectionAt(anchor))));
                        break;
                    case FieldType.NumPages:
                        targets.Add(new Target(i, Kind.PageCount, code));
                        break;
                    case FieldType.SectionPages:
                        targets.Add(new Target(i, Kind.SectionPageCount, code, Section: SectionAt(anchor)));
                        break;
                    case FieldType.IndexEntry when indexed:
                        string? range = WordIndex.RangeBookmark(code);
                        if (range != null && wrapper.Bookmarks.Exists(range))
                        {
                            if (!bookmarkEndMarkers.TryGetValue(range, out string? endMarker))
                            {
                                endMarker = EndMarkerFor(bookmarkEndMarkers.Count + 1);
                                bookmarkEndMarkers[range] = endMarker;
                            }
                            int rangeStart = wrapper.Bookmarks[range].Range.Start;
                            targets.Add(new Target(i, Kind.IndexEntry, code, BookmarkMarker(range), SectionAt(rangeStart), endMarker,
                                Chapter: ChapterOf(rangeStart, SectionAt(rangeStart))));
                            break;
                        }
                        if (range != null)
                        {
                            warnings?.Add(string.Format(CultureInfo.InvariantCulture, "XE \\r {0}: there is no bookmark of that name; the entry's own page is used.", range));
                        }
                        string entryMarker = MarkerFor(1000 + i);
                        OpenXmlElement entryStart = field.Range.StartElement;
                        edits.Add(() => entryStart.InsertBeforeSelf(MarkerRun(entryMarker)));
                        targets.Add(new Target(i, Kind.IndexEntry, code, entryMarker, SectionAt(anchor), Chapter: ChapterOf(anchor, SectionAt(anchor))));
                        break;
                    case FieldType.Index:
                        paragraphs ??= new BodyParagraphs(wrapper);
                        targets.Add(new Target(i, Kind.Index, code, Scope: IndexScopeOf(wrapper, code, fields, paragraphs, warnings)));
                        break;
                    case FieldType.StyleRef:
                        paragraphs ??= new BodyParagraphs(wrapper);
                        string? value = StyleRefValue(code, anchor, paragraphs, warnings);
                        if (value != null)
                        {
                            targets.Add(new Target(i, Kind.Fixed, code, Value: value));
                        }
                        break;
                }
            }

            foreach (Action edit in edits)
            {
                edit();
            }

            //The markers go in after the fields are listed, and in their own 1-point run so that they barely change the layout.
            foreach ((string name, string marker) in bookmarkMarkers)
            {
                InsertMarker(wrapper, wrapper.Bookmarks[name].Range.Start, marker);
            }
            foreach ((string name, string marker) in bookmarkEndMarkers)
            {
                InsertMarker(wrapper, wrapper.Bookmarks[name].Range.End, marker);
            }

            //Where each section starts: needed for SECTIONPAGES, and for page numbers when a later section restarts or reformats them. One
            //section needs none: it starts on page 1.
            bool numbered = sections.Skip(1).Any(s => s.Start != null || s.Format != sections[0].Format);
            bool needed = targets.Any(t => t.Kind == Kind.SectionPageCount)
                || (numbered && targets.Any(t => t.Kind is Kind.PageOfField or Kind.PageOfBookmark or Kind.RelativePageOfBookmark or Kind.IndexEntry));
            if (wrapper.Sections.Count > 1 && needed)
            {
                for (int s = 0; s < wrapper.Sections.Count; s++)
                {
                    string marker = SectionMarkerFor(s);
                    InsertMarker(wrapper, wrapper.Sections[s].Range.Start, marker);
                    sectionMarkers.Add(marker);
                }
            }

            UnlinkQuotingFields(wrapper);
        }
        return (stream.ToArray(), new Plan(targets, sections, sectionMarkers));
    }

    private static void InsertMarker(WordprocessingDocumentWrapper wrapper, int start, string marker)
    {
        wrapper.Range(start, start).InsertBefore(marker);
        wrapper.Range(start, start + marker.Length).Font.Size = 1;
    }

    //The page numbering of each section, from its w:pgNumType, in the order of the sections.
    private static List<SectionInfo> SectionsOf(WordprocessingDocumentWrapper wrapper, List<string>? warnings)
    {
        List<SectionProperties> properties = [.. wrapper.WordprocessingDocument.MainDocumentPart?.Document?.Body?.Descendants<SectionProperties>() ?? []];
        List<SectionInfo> sections = [];
        for (int s = 0; s < wrapper.Sections.Count; s++)
        {
            PageNumberType? numbering = s < properties.Count ? properties[s].GetFirstChild<PageNumberType>() : null;
            string? format = PageNumberFormat.FromSectionFormat(numbering?.Format?.InnerText, out bool supported);
            if (!supported)
            {
                warnings?.Add(string.Format(CultureInfo.InvariantCulture,
                    "Section {0} numbers its pages as {1}, which is not supported; those page numbers are written in digits.", s + 1, numbering!.Format!.InnerText));
            }
            bool continuous = s > 0 && wrapper.Sections[s].PageSetup.SectionStart == SectionStart.Continuous;
            int? chapterLevel = numbering?.ChapterStyle?.Value is byte level and >= 1 and <= 9 ? level : null;
            string separator = numbering?.ChapterSeparator?.InnerText switch
            {
                "period" => ".",
                "colon" => ":",
                "emDash" => "\u2014",
                "enDash" => "\u2013",
                _ => "-",
            };
            sections.Add(new SectionInfo(numbering?.Start?.Value, format, continuous, chapterLevel, separator));
        }
        return sections;
    }

    //STYLEREF in the body, as Word works it out there: the nearest paragraph in the style, looking back from the field and then forward.
    //Its text; or with \n, \r or \w its list number (\t without literal words); with \p "above" or "below" (after the number, if
    //one is asked for). \l only matters in a header or footer. Null (with a warning) when no paragraph has the style.
    private static string? StyleRefValue(string code, int anchor, BodyParagraphs paragraphs, List<string>? warnings)
    {
        Match match = StyleRefPattern().Match(code);
        if (!match.Success)
        {
            return null;
        }
        string style = match.Groups["style"].Value;
        HashSet<char> switches = [.. FieldSwitch().Matches(code[match.Length..]).Select(m => char.ToLowerInvariant(m.Groups["name"].Value[0]))];
        foreach (char other in switches.Where(c => !"nrwtpl".Contains(c, StringComparison.Ordinal)))
        {
            warnings?.Add(string.Format(CultureInfo.InvariantCulture, "STYLEREF \\{0} is not supported and is ignored.", other));
        }

        static string Normal(string name) => name.Replace(" ", string.Empty, StringComparison.Ordinal);
        bool InStyle(int i) => string.Equals(Normal(paragraphs.Styles[i]), Normal(style), StringComparison.OrdinalIgnoreCase);
        int here = paragraphs.At(anchor);
        int found = -1;
        for (int i = here; i >= 0 && found < 0; i--)
        {
            found = InStyle(i) ? i : -1;
        }
        for (int i = here + 1; i < paragraphs.Styles.Count && found < 0; i++)
        {
            found = InStyle(i) ? i : -1;
        }
        if (found < 0)
        {
            warnings?.Add(string.Format(CultureInfo.InvariantCulture, "STYLEREF \"{0}\": no paragraph has that style; it is left as it is.", style));
            return null;
        }

        char? numbering = "wrn".Where(switches.Contains).Select(c => (char?)c).FirstOrDefault();
        string value = numbering is char context
            ? paragraphs.Numbers.Number(found, context, here, switches.Contains('t'))
            : PageNumberFormat.ApplyCase(paragraphs.Texts[found].TrimEnd('\r', '\a', '\n'), code);
        if (switches.Contains('p'))
        {
            string position = found <= here ? "above" : "below";
            value = numbering == null ? position : value + " " + position;
        }
        return value;
    }

    //What an INDEX field takes from the document's structure: its \b bookmark's XE fields, and its \s SEQ field's number at each XE field.
    private static IndexScope IndexScopeOf(WordprocessingDocumentWrapper wrapper, string code, List<(FieldWrapper Field, int Anchor)> fields,
        BodyParagraphs paragraphs, List<string>? warnings)
    {
        Dictionary<char, string?> switches = WordIndex.IndexSwitches(code);
        HashSet<int>? included = null;
        if (switches.TryGetValue('b', out string? bookmark))
        {
            if (bookmark != null && wrapper.Bookmarks.Exists(bookmark))
            {
                RangeWrapper range = wrapper.Bookmarks[bookmark].Range;
                included = [.. Enumerable.Range(0, fields.Count)
                    .Where(i => fields[i].Field.Type == FieldType.IndexEntry && fields[i].Anchor >= range.Start && fields[i].Anchor <= range.End)];
            }
            else
            {
                warnings?.Add(string.Format(CultureInfo.InvariantCulture, "INDEX \\b {0}: there is no bookmark of that name; every entry is used.", bookmark));
            }
        }

        Dictionary<int, string>? chapters = null;
        if (switches.TryGetValue('s', out string? identifier) && identifier != null)
        {
            chapters = Chapters(identifier, fields, paragraphs);
        }
        return new IndexScope(included, chapters, switches.GetValueOrDefault('d') ?? "-");
    }

    //The value of the SEQ identifier at each XE field, counting through the document as Word does: each SEQ field adds one, \c repeats
    //the last number, \r n starts again at n, and \s n starts again at 0 after each heading of level n or higher.
    private static Dictionary<int, string> Chapters(string identifier, List<(FieldWrapper Field, int Anchor)> fields, BodyParagraphs paragraphs)
    {
        List<(int Position, int Order, int Field, int Heading)> events = [];
        int resetLevel = 0;
        for (int i = 0; i < fields.Count; i++)
        {
            FieldType type = fields[i].Field.Type;
            if (type == FieldType.Sequence && string.Equals(WordIndex.Sequence(fields[i].Field.Code.Text).Identifier, identifier, StringComparison.OrdinalIgnoreCase))
            {
                events.Add((fields[i].Anchor, i + 1, i, 0));
                if (WordIndex.Sequence(fields[i].Field.Code.Text).Switches.GetValueOrDefault('s') is string level
                    && int.TryParse(level, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n))
                {
                    resetLevel = Math.Max(resetLevel, n);
                }
            }
            else if (type == FieldType.IndexEntry)
            {
                events.Add((fields[i].Anchor, i + 1, i, 0));
            }
        }
        for (int p = 0; p < paragraphs.Starts.Count; p++)
        {
            if (paragraphs.HeadingLevel(p) is > 0 and int heading)
            {
                events.Add((paragraphs.Starts[p], 0, -1, heading));
            }
        }

        Dictionary<int, string> chapters = [];
        int counter = 0;
        string format = string.Empty;
        foreach ((int _, int _, int field, int heading) in events.OrderBy(e => e.Position).ThenBy(e => e.Order))
        {
            if (field < 0)
            {
                if (heading <= resetLevel)
                {
                    counter = 0;
                }
                continue;
            }
            string fieldCode = fields[field].Field.Code.Text;
            if (fields[field].Field.Type == FieldType.IndexEntry)
            {
                chapters[field] = PageNumberFormat.Apply(counter, format, out _);
                continue;
            }
            Dictionary<char, string?> seq = WordIndex.Sequence(fieldCode).Switches;
            if (seq.GetValueOrDefault('r') is string restart && int.TryParse(restart, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value))
            {
                counter = value;
            }
            else if (!seq.ContainsKey('c'))
            {
                counter++;
            }
            format = fieldCode;
        }
        return chapters;
    }

    //The renderer recalculates header and footer fields. A STYLEREF there (a running head) or a REF copies body text, and with it any
    //marker at the start of a heading or bookmark, onto other pages, where it would be found first. In the marked copy only, such fields
    //become plain text: their stored result, which the clean document keeps as a field.
    private static void UnlinkQuotingFields(WordprocessingDocumentWrapper wrapper)
    {
        foreach (SectionWrapper section in wrapper.Sections)
        {
            foreach (HeaderFooterWrapperCollection stories in new[] { section.Headers, section.Footers })
            {
                foreach (HeaderFooterIndex index in Enum.GetValues<HeaderFooterIndex>())
                {
                    //Range creates a header or footer that does not exist, so only existing ones are read.
                    HeaderFooterWrapper story = stories[index];
                    if (!story.Exists)
                    {
                        continue;
                    }
                    foreach (FieldWrapper field in story.Range.Fields.ToList())
                    {
                        if (field.Type is FieldType.StyleRef or FieldType.Ref)
                        {
                            field.Unlink();
                        }
                    }
                }
            }
        }
    }

    private static (string? Name, bool Relative) BookmarkOf(FieldWrapper field, List<string>? warnings)
    {
        string code = field.Code.Text;
        Match match = PageRefPattern().Match(code);
        if (!match.Success)
        {
            warnings?.Add(string.Format(CultureInfo.InvariantCulture, "PAGEREF without a bookmark name is left as it is: {0}", code.Trim()));
            return (null, false);
        }
        return (match.Groups["name"].Value, RelativePositionSwitch().IsMatch(code));
    }

    private static (Dictionary<int, string> Results, Dictionary<int, List<IndexLine>> Indexes) Measure(Plan plan, IReadOnlyList<string> pages, List<string>? warnings)
    {
        Dictionary<int, string> results = [];
        Dictionary<int, List<IndexLine>> indexes = [];
        List<IndexOccurrence> occurrences = [];
        HashSet<string> reported = new(StringComparer.Ordinal);
        string Format(Target target, int value, string? sectionFormat = null)
        {
            //The section's format comes first, so that a \* number switch in the field wins, as it does in Word.
            string code = sectionFormat == null ? target.Code : "\\* " + sectionFormat + " " + target.Code;
            string text = PageNumberFormat.Apply(value, code, out string? unsupported);
            if (unsupported != null && warnings != null && reported.Add(unsupported))
            {
                warnings.Add(string.Format(CultureInfo.InvariantCulture, "The \\* {0} number format is not supported; those numbers are written in digits.", unsupported));
            }
            return text;
        }

        int? PageOf(string marker)
        {
            for (int p = 0; p < pages.Count; p++)
            {
                if (pages[p].Contains(marker, StringComparison.Ordinal))
                {
                    return p + 1;
                }
            }
            return null;
        }

        //The first page of each section: page 1 for the first; from the markers for the others, or null when they were not placed (one
        //section, or sections that do not matter) or were not found.
        List<int?> firstPages = [.. plan.Sections.Select((_, s) => s == 0 ? 1 : plan.SectionMarkers.Count > s ? PageOf(plan.SectionMarkers[s]) : null)];

        //The number Word shows on a physical page of a section: counted from the section's restart, or carried on from the section before.
        int? Number(int page, int section)
        {
            if (plan.SectionMarkers.Count == 0)
            {
                return (plan.Sections.Count > 0 ? plan.Sections[0].Start ?? 1 : 1) + page - 1;
            }
            int number = plan.Sections[0].Start ?? 1;
            for (int s = 1; s <= section; s++)
            {
                if (firstPages[s] == null || firstPages[s - 1] == null)
                {
                    return null;
                }
                number = plan.Sections[s].Start ?? number + firstPages[s]!.Value - firstPages[s - 1]!.Value;
            }
            return firstPages[section] == null ? null : number + page - firstPages[section]!.Value;
        }

        //A page number as Word prints it in the target's section: in the section's format, after the chapter number when it has one.
        string PageNumber(Target target, int number)
        {
            string text = Format(target, number, SectionFormat(target.Section));
            return target.Chapter == null ? text : target.Chapter + plan.Sections[target.Section].ChapterSeparator + text;
        }

        string? SectionFormat(int section)
        {
            return section < plan.Sections.Count ? plan.Sections[section].Format : null;
        }

        void NotFound(Target target, string what)
        {
            warnings?.Add(string.Format(CultureInfo.InvariantCulture,
                "Field {0} ({1}): {2} was not found in the PDF (hidden text?); it is left as it is.", target.FieldIndex, target.Code.Trim(), what));
        }

        foreach (Target target in plan.Targets)
        {
            switch (target.Kind)
            {
                case Kind.Fixed:
                    results[target.FieldIndex] = target.Value!;
                    break;
                case Kind.PageCount:
                    results[target.FieldIndex] = Format(target, pages.Count);
                    break;
                case Kind.SectionPageCount:
                    int? count = SectionPages(plan, firstPages, target.Section, pages.Count);
                    if (count == null)
                    {
                        NotFound(target, "the start of its section, or of the next,");
                        break;
                    }
                    results[target.FieldIndex] = Format(target, count.Value);
                    break;
                case Kind.PageOfField:
                case Kind.PageOfBookmark:
                    int? page = PageOf(target.Marker!);
                    int? number = page == null ? null : Number(page.Value, target.Section);
                    if (number == null)
                    {
                        NotFound(target, target.Kind == Kind.PageOfField ? "its marker" : "its bookmark's marker, or the start of its section,");
                        break;
                    }
                    results[target.FieldIndex] = PageNumber(target, number.Value);
                    break;
                case Kind.RelativePageOfBookmark:
                    int? fieldPage = PageOf(target.Marker!);
                    int? bookmarkPage = PageOf(target.OtherMarker!);
                    int? bookmarkNumber = bookmarkPage == null ? null : Number(bookmarkPage.Value, target.Section);
                    if (fieldPage == null || bookmarkNumber == null)
                    {
                        NotFound(target, "its marker, or its bookmark's,");
                        break;
                    }
                    results[target.FieldIndex] = fieldPage == bookmarkPage
                        ? (target.BookmarkBefore ? "above" : "below")
                        : "on page " + PageNumber(target, bookmarkNumber.Value);
                    break;
                case Kind.IndexEntry:
                    int? entryPage = PageOf(target.Marker!);
                    int? entryNumber = entryPage == null ? null : Number(entryPage.Value, target.Section);
                    if (entryNumber == null)
                    {
                        NotFound(target, "its marker");
                        break;
                    }
                    string? endNumber = null;
                    if (target.OtherMarker != null && PageOf(target.OtherMarker) is int endPage && Number(endPage, target.Section) is int end)
                    {
                        endNumber = PageNumber(target, end);
                    }
                    occurrences.Add(new IndexOccurrence(target.FieldIndex, target.Code, entryPage!.Value, PageNumber(target, entryNumber.Value), endNumber));
                    break;
            }
        }

        foreach (Target target in plan.Targets.Where(t => t.Kind == Kind.Index))
        {
            //This index's entries: those in its \b bookmark, each page number with its \s chapter number.
            IndexScope scope = target.Scope!;
            List<IndexOccurrence> entries = [.. occurrences
                .Where(o => scope.Included == null || scope.Included.Contains(o.FieldIndex))
                .Select(o => scope.Chapters != null && scope.Chapters.TryGetValue(o.FieldIndex, out string? chapter)
                    ? o with { Number = chapter + scope.Separator + o.Number, EndNumber = o.EndNumber == null ? null : chapter + scope.Separator + o.EndNumber }
                    : o)];
            indexes[target.FieldIndex] = WordIndex.Build(target.Code, entries, out List<string> unsupported);
            foreach (string name in unsupported)
            {
                warnings?.Add(string.Format(CultureInfo.InvariantCulture, "INDEX {0} is not supported and is ignored.", name));
            }
        }
        return (results, indexes);
    }

    //The pages of a section: from its first page to the page before the next section's, or to that page itself when the next section
    //starts on the same page (a continuous break). Null when a first page is not known.
    private static int? SectionPages(Plan plan, List<int?> firstPages, int section, int pageCount)
    {
        if (plan.SectionMarkers.Count == 0)
        {
            return pageCount;
        }
        int? first = firstPages[section];
        if (first == null)
        {
            return null;
        }
        if (section == plan.Sections.Count - 1)
        {
            return pageCount - first.Value + 1;
        }
        int? next = firstPages[section + 1];
        if (next == null)
        {
            return null;
        }
        int last = plan.Sections[section + 1].Continuous ? next.Value : next.Value - 1;
        return Math.Max(last - first.Value + 1, 1);
    }

    private static (byte[] Document, bool Changed) Apply(byte[] document, Dictionary<int, string> results, Dictionary<int, List<IndexLine>> indexes, List<string>? warnings)
    {
        using MemoryStream stream = OpenCopy(document);
        bool changed = false;
        using (WordprocessingDocumentWrapper wrapper = WordprocessingDocumentWrapper.Open(stream, true))
        {
            List<FieldWrapper> fields = [.. FieldsOf(wrapper).Select(f => f.Field)];
            foreach ((int index, string result) in results)
            {
                FieldWrapper field = fields[index];
                if (field.Result.Text == result)
                {
                    continue;
                }
                try
                {
                    field.Result.Text = result;
                    changed = true;
                }
                catch (NotSupportedException e)
                {
                    warnings?.Add(string.Format(CultureInfo.InvariantCulture, "Field {0} ({1}): {2}", index, field.Code.Text.Trim(), e.Message));
                }
            }
            foreach ((int index, List<IndexLine> lines) in indexes)
            {
                FieldWrapper field = fields[index];
                string? problem = "the INDEX field is a simple field (w:fldSimple), which this does not rewrite";
                if (field.Range.StartElement is Run begin && field.Range.EndElement is Run end
                    && wrapper.WordprocessingDocument.MainDocumentPart is { } main)
                {
                    changed |= WordIndex.Write(begin, end, lines, main, out problem);
                }
                if (problem != null)
                {
                    warnings?.Add(string.Format(CultureInfo.InvariantCulture, "Field {0}: {1}; it is left as it is.", index, problem));
                }
            }
        }
        return changed ? (stream.ToArray(), true) : (document, false);
    }
}
