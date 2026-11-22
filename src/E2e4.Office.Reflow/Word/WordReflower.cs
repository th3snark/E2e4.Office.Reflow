using System.Globalization;
using System.Text.RegularExpressions;

using DocumentFormat.OpenXml.Wordprocessing;

using OpenXml.Wrappers.Word;

namespace E2e4.Office.Reflow.Word;

/// <summary>
/// Fills in the results of a Word document's layout-dependent body fields (<c>PAGEREF</c>, including the page numbers of a table of
/// contents, and <c>PAGE</c>, <c>NUMPAGES</c> and <c>SECTIONPAGES</c> in the body) from where Microsoft's renderer puts things.
/// </summary>
/// <remarks>
/// <para>
/// The renderer behind Graph's PDF conversion recalculates fields in headers and footers but prints the stored result of every field in
/// the body (<c>docs/spike-graph-pdf-fields.md</c>). So each pass converts a marked copy of the document: a 1-point marker at the start of
/// each bookmark a <c>PAGEREF</c> points to, and a marker as the result of each body <c>PAGE</c> field. The page each marker lands on gives
/// the results, which are written into the clean document. Passes repeat until a conversion confirms every result. Writing a longer number
/// can move later text to another page, so two conversions are usual.
/// </para>
/// <para>
/// Page numbers are physical positions (the first page is 1). When a section restarts or reformats its numbering, the results may differ
/// from Word's, and <see cref="WordReflowResult.Warnings"/> says so.
/// </para>
/// </remarks>
public sealed partial class WordReflower
{
    private enum Kind
    {
        PageOfBookmark,
        PageOfField,
        PageCount,
    }

    private sealed record Target(int FieldIndex, Kind Kind, string? Marker, string Code);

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
    /// Fills in the results of the document's layout-dependent body fields.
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
            (byte[] marked, List<Target> targets) = pass == 1 ? MarkInput(current, report) : Mark(current, report);
            if (targets.Count == 0)
            {
                return new WordReflowResult(current, pass - 1, true, warnings);
            }

            byte[] pdf = await _converter.ToPdfAsync(marked, fileName, cancellationToken).ConfigureAwait(false);
            Dictionary<int, string> results = Measure(targets, PdfPages.ReadTexts(pdf), report);
            (byte[] updated, bool changed) = Apply(current, results, report);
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

    private static string MarkerFor(int number)
    {
        return string.Format(CultureInfo.InvariantCulture, "QZ{0:D4}ZQ", number);
    }

    //The first pass is the one that opens the caller's bytes, so it is where a file that is not a Word document shows up. That is the
    //caller's mistake, not a passing failure, so it becomes a ReflowException (which a host does not retry).
    private static (byte[] Marked, List<Target> Targets) MarkInput(byte[] document, List<string>? warnings)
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

    private static (byte[] Marked, List<Target> Targets) Mark(byte[] document, List<string>? warnings)
    {
        using MemoryStream stream = OpenCopy(document);
        List<Target> targets = [];
        using (WordprocessingDocumentWrapper wrapper = WordprocessingDocumentWrapper.Open(stream, true))
        {
            if (warnings != null)
            {
                WarnAboutNumbering(wrapper, warnings);
            }

            //Table-of-contents entries point at hidden _Toc bookmarks.
            wrapper.Bookmarks.ShowHidden = true;
            List<FieldWrapper> fields = wrapper.Fields.ToList();
            int sections = wrapper.Sections.Count;
            Dictionary<string, string> bookmarkMarkers = new(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < fields.Count; i++)
            {
                FieldWrapper field = fields[i];
                switch (field.Type)
                {
                    case FieldType.PageRef:
                        string? name = BookmarkOf(field, warnings);
                        if (name == null)
                        {
                            break;
                        }
                        if (!wrapper.Bookmarks.Exists(name))
                        {
                            warnings?.Add(string.Format(CultureInfo.InvariantCulture, "PAGEREF {0}: there is no bookmark of that name.", name));
                            break;
                        }
                        if (!bookmarkMarkers.TryGetValue(name, out string? marker))
                        {
                            marker = MarkerFor(bookmarkMarkers.Count + 1);
                            bookmarkMarkers[name] = marker;
                        }
                        targets.Add(new Target(i, Kind.PageOfBookmark, marker, field.Code.Text));
                        break;
                    case FieldType.Page:
                        string pageMarker = MarkerFor(1000 + i);
                        field.Result.Text = pageMarker;
                        field.Result.Font.Size = 1;
                        targets.Add(new Target(i, Kind.PageOfField, pageMarker, field.Code.Text));
                        break;
                    case FieldType.NumPages:
                        targets.Add(new Target(i, Kind.PageCount, null, field.Code.Text));
                        break;
                    case FieldType.SectionPages:
                        if (sections == 1)
                        {
                            targets.Add(new Target(i, Kind.PageCount, null, field.Code.Text));
                        }
                        else
                        {
                            warnings?.Add("SECTIONPAGES in the body of a document with more than one section is left as it is.");
                        }
                        break;
                }
            }

            //The markers go in after the fields are listed, and in their own 1-point run so that they barely change the layout.
            foreach ((string name, string marker) in bookmarkMarkers)
            {
                int start = wrapper.Bookmarks[name].Range.Start;
                wrapper.Range(start, start).InsertBefore(marker);
                wrapper.Range(start, start + marker.Length).Font.Size = 1;
            }

            UnlinkQuotingFields(wrapper);
        }
        return (stream.ToArray(), targets);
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

    private static string? BookmarkOf(FieldWrapper field, List<string>? warnings)
    {
        string code = field.Code.Text;
        Match match = PageRefPattern().Match(code);
        if (!match.Success)
        {
            warnings?.Add(string.Format(CultureInfo.InvariantCulture, "PAGEREF without a bookmark name is left as it is: {0}", code.Trim()));
            return null;
        }
        if (RelativePositionSwitch().IsMatch(code))
        {
            warnings?.Add(string.Format(CultureInfo.InvariantCulture, "PAGEREF {0} \\p (above/below) is left as it is.", match.Groups["name"].Value));
            return null;
        }
        return match.Groups["name"].Value;
    }

    private static void WarnAboutNumbering(WordprocessingDocumentWrapper wrapper, List<string> warnings)
    {
        IEnumerable<PageNumberType> numbering = wrapper.WordprocessingDocument.MainDocumentPart?.Document?.Descendants<PageNumberType>() ?? [];
        if (numbering.Any(n => n.Start != null || (n.Format != null && n.Format.Value != NumberFormatValues.Decimal)))
        {
            warnings.Add("A section restarts or reformats its page numbers; results are physical page positions and may differ from Word's.");
        }
    }

    private static Dictionary<int, string> Measure(List<Target> targets, IReadOnlyList<string> pages, List<string>? warnings)
    {
        Dictionary<int, string> results = [];
        HashSet<string> reported = new(StringComparer.Ordinal);
        string Format(Target target, int value)
        {
            string text = PageNumberFormat.Apply(value, target.Code, out string? unsupported);
            if (unsupported != null && warnings != null && reported.Add(unsupported))
            {
                warnings.Add(string.Format(CultureInfo.InvariantCulture, "The \\* {0} number format is not supported; those numbers are written in digits.", unsupported));
            }
            return text;
        }

        foreach (Target target in targets)
        {
            if (target.Kind == Kind.PageCount)
            {
                results[target.FieldIndex] = Format(target, pages.Count);
                continue;
            }

            int page = -1;
            for (int p = 0; p < pages.Count && page < 0; p++)
            {
                if (pages[p].Contains(target.Marker!, StringComparison.Ordinal))
                {
                    page = p + 1;
                }
            }
            if (page < 0)
            {
                warnings?.Add(string.Format(CultureInfo.InvariantCulture,
                    "Field {0}: its marker was not found in the PDF (hidden text, or a bookmark outside the body?); it is left as it is.", target.FieldIndex));
                continue;
            }
            results[target.FieldIndex] = Format(target, page);
        }
        return results;
    }

    private static (byte[] Document, bool Changed) Apply(byte[] document, Dictionary<int, string> results, List<string>? warnings)
    {
        using MemoryStream stream = OpenCopy(document);
        bool changed = false;
        using (WordprocessingDocumentWrapper wrapper = WordprocessingDocumentWrapper.Open(stream, true))
        {
            List<FieldWrapper> fields = wrapper.Fields.ToList();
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
        }
        return changed ? (stream.ToArray(), true) : (document, false);
    }
}
