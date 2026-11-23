using System.Globalization;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

using OpenXml.Wrappers.Word;

namespace E2e4.Office.Reflow.Examples;

/// <summary>A piece of a line: text, or a field (its code and the placeholder result it is written with).</summary>
internal sealed record Part(string? Text, string? Code = null, string Placeholder = "?")
{
    public static implicit operator Part(string text)
    {
        return new Part(text);
    }
}

/// <summary>
/// Writes a document a paragraph at a time with E2e4.OpenXml.Wrappers, the way a generator would: layout-dependent fields get placeholder
/// results, for Reflow to fill in.
/// </summary>
internal sealed class Builder(WordprocessingDocumentWrapper document)
{
    private bool _first = true;

    public WordprocessingDocumentWrapper Document { get; } = document;

    /// <summary>A field in a line, written with a placeholder result.</summary>
    public static Part Field(string code, string placeholder = "?")
    {
        return new Part(null, code, placeholder);
    }

    /// <summary>A new paragraph at the end (the document's first, empty paragraph the first time).</summary>
    public ParagraphWrapper Paragraph(string? style = null, params Part[] parts)
    {
        ParagraphWrapper paragraph = _first ? Document.Paragraphs[0] : Document.Paragraphs.Add();
        _first = false;
        paragraph.Range.Text = string.Empty;
        //A new paragraph takes the formatting of the one before, as in Word; a page break before it is not wanted twice.
        paragraph.Range.ParagraphFormat.PageBreakBefore = null;
        if (style != null)
        {
            paragraph.Style = style;
        }
        Append(paragraph.Range, parts);
        return paragraph;
    }

    /// <summary>
    /// Updates the fields the wrapper works out (dates, SEQ, REF and so on), but not STYLEREF and INDEX: those keep their placeholders for
    /// a reflow to fill in. The wrapper works them out too (from 1.10.0), but here before <c>Ooxml</c> numbers the headings, and an index with
    /// page numbers estimated rather than laid out.
    /// </summary>
    public static void UpdateFields(WordprocessingDocumentWrapper document)
    {
        foreach (FieldWrapper field in document.Fields.ToList())
        {
            if (field.Type is not (FieldType.StyleRef or FieldType.Index))
            {
                field.Update();
            }
        }
    }

    /// <summary>Text and fields added at the end of a range (a paragraph, a footnote's paragraph, a text box's paragraph, a header).</summary>
    public static void Append(RangeWrapper range, params Part[] parts)
    {
        foreach (Part part in parts)
        {
            if (part.Code == null)
            {
                range.InsertAfter(part.Text ?? string.Empty);
            }
            else
            {
                range.Fields.Add(range, part.Code).Result.Text = part.Placeholder;
            }
        }
    }

    /// <summary>A heading, starting a new page when asked.</summary>
    public ParagraphWrapper Heading(int level, string text, bool newPage = false)
    {
        ParagraphWrapper heading = Paragraph("Heading " + level.ToString(CultureInfo.InvariantCulture), text);
        if (newPage)
        {
            heading.Range.ParagraphFormat.PageBreakBefore = true;
        }
        return heading;
    }

    /// <summary>Paragraphs of prose; returns the first, to hang index entries or bookmarks on.</summary>
    public ParagraphWrapper Prose(Prose prose, int paragraphs)
    {
        ParagraphWrapper first = Paragraph(null, prose.Next());
        for (int i = 1; i < paragraphs; i++)
        {
            Paragraph(null, prose.Next());
        }
        return first;
    }

    /// <summary>An index entry (XE) at the end of a paragraph.</summary>
    public void Entry(ParagraphWrapper paragraph, string entry, string switches = "")
    {
        Document.Fields.Add(paragraph.Range, "XE \"" + entry + "\"" + (switches.Length == 0 ? string.Empty : " " + switches));
    }

    /// <summary>A header or footer of a section: text and fields.</summary>
    public static void HeaderFooter(RangeWrapper range, string style, ParagraphAlignment alignment, params Part[] parts)
    {
        range.Text = string.Empty;
        range.Style = style;
        range.ParagraphFormat.Alignment = alignment;
        Append(range, parts);
    }
}

/// <summary>Changes the wrapper has no member for, made in the package's XML after it is written.</summary>
internal static class Ooxml
{
    /// <summary>
    /// A list numbering for headings: each style gets a level of one list, with that level's text and format. Only headings that
    /// <paramref name="include"/> accepts (given the section, from 0, and the heading's text) are numbered.
    /// </summary>
    public static void NumberHeadings(WordprocessingDocument word, Func<int, string, bool> include, params (string StyleId, string Text, NumberFormatValues Format)[] levels)
    {
        MainDocumentPart main = word.MainDocumentPart!;
        NumberingDefinitionsPart part = main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>();
        part.Numbering ??= new Numbering();
        int abstractId = part.Numbering.Elements<AbstractNum>().Select(a => a.AbstractNumberId?.Value ?? 0).DefaultIfEmpty(0).Max() + 1;
        int numberId = part.Numbering.Elements<NumberingInstance>().Select(n => n.NumberID?.Value ?? 0).DefaultIfEmpty(0).Max() + 1;
        AbstractNum list = new() { AbstractNumberId = abstractId };
        for (int level = 0; level < levels.Length; level++)
        {
            list.Append(new Level(
                new StartNumberingValue { Val = 1 },
                new NumberingFormat { Val = levels[level].Format },
                new LevelText { Val = levels[level].Text },
                new PreviousParagraphProperties(new Tabs(new TabStop { Val = TabStopValues.Number, Position = 720 })))
            { LevelIndex = level });
        }
        part.Numbering.InsertAt(list, part.Numbering.Elements<AbstractNum>().Count());
        part.Numbering.Append(new NumberingInstance(new AbstractNumId { Val = abstractId }) { NumberID = numberId });

        int section = 0;
        foreach (Paragraph paragraph in main.Document!.Body!.Elements<Paragraph>())
        {
            string style = paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? string.Empty;
            int level = Array.FindIndex(levels, l => l.StyleId == style);
            string text = string.Concat(paragraph.Elements<Run>().SelectMany(r => r.Elements<Text>()).Select(t => t.Text));
            if (level >= 0 && include(section, text))
            {
                //w:numPr goes where the schema puts it: after the style, keep and page-break settings, before everything else.
                NumberingProperties numbering = new(new NumberingLevelReference { Val = level }, new NumberingId { Val = numberId });
                ParagraphProperties properties = paragraph.ParagraphProperties!;
                OpenXmlElement? after = properties.ChildElements.LastOrDefault(e => e is ParagraphStyleId or KeepNext or KeepLines or PageBreakBefore or FrameProperties or WidowControl);
                if (after != null)
                {
                    after.InsertAfterSelf(numbering);
                }
                else
                {
                    properties.PrependChild(numbering);
                }
            }
            if (paragraph.ParagraphProperties?.GetFirstChild<SectionProperties>() != null)
            {
                section++;
            }
        }
    }

    /// <summary>
    /// Starts a new section at the paragraph whose text is <paramref name="headingText"/>: the paragraph before it ends the section before,
    /// holding a copy of the document's section properties (headers, footers and page set-up) with the break's type, as Word saves it.
    /// (The wrapper's Sections.Add leaves an empty paragraph in the heading's style, which a table of contents would list.)
    /// </summary>
    public static void BreakSectionBefore(WordprocessingDocument word, string headingText, SectionMarkValues type)
    {
        BreakSectionBefore(word, p => string.Concat(p.Descendants<Text>().Select(t => t.Text)) == headingText, type);
    }

    /// <summary>Starts a new section at the first paragraph that <paramref name="match"/> accepts.</summary>
    public static void BreakSectionBefore(WordprocessingDocument word, Func<Paragraph, bool> match, SectionMarkValues type)
    {
        Body body = word.MainDocumentPart!.Document!.Body!;
        Paragraph heading = body.Elements<Paragraph>().First(match);
        Paragraph previous = heading.ElementsBefore().OfType<Paragraph>().Last();

        //A section's properties sit at its end, and their w:type says how that section starts. The section being split is the one whose
        //properties come next after the heading: the part before the heading keeps a copy of them (and so how it starts), and the part
        //from the heading on, which keeps the originals, starts as asked.
        SectionProperties current = heading.ElementsAfter().OfType<Paragraph>().Prepend(heading)
            .Select(p => p.ParagraphProperties?.GetFirstChild<SectionProperties>()).FirstOrDefault(s => s != null)
            ?? body.Elements<SectionProperties>().Last();
        SectionProperties before = (SectionProperties)current.CloneNode(true);
        ParagraphProperties paragraphProperties = previous.ParagraphProperties ?? previous.PrependChild(new ParagraphProperties());
        paragraphProperties.Append(before);

        current.RemoveAllChildren<SectionType>();
        OpenXmlElement? last = current.ChildElements.LastOrDefault(e => e is HeaderReference or FooterReference or FootnoteProperties or EndnoteProperties);
        SectionType sectionType = new() { Val = type };
        if (last != null)
        {
            last.InsertAfterSelf(sectionType);
        }
        else
        {
            current.PrependChild(sectionType);
        }
        heading.ParagraphProperties?.RemoveAllChildren<PageBreakBefore>();
    }

    /// <summary>
    /// Keeps a different first page (no header or footer on a title page) for the first section only: a section break copies the
    /// document's section properties, setting and all.
    /// </summary>
    public static void TitlePageInFirstSectionOnly(WordprocessingDocument word)
    {
        foreach (SectionProperties properties in word.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Skip(1))
        {
            properties.RemoveAllChildren<TitlePage>();
        }
    }

    /// <summary>Sets a section, counted from 0, in columns.</summary>
    public static void SetColumns(WordprocessingDocument word, int section, int columns)
    {
        SectionProperties properties = word.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().ElementAt(section);
        properties.RemoveAllChildren<Columns>();
        OpenXmlElement? next = properties.ChildElements.FirstOrDefault(e => e is FormProtection or VerticalTextAlignmentOnPage or NoEndnote
            or TitlePage or TextDirection or BiDi or GutterOnRight or DocGrid or PrinterSettingsReference or SectionPropertiesChange);
        Columns element = new() { ColumnCount = (short)columns, Space = "708" };
        if (next != null)
        {
            next.InsertBeforeSelf(element);
        }
        else
        {
            properties.Append(element);
        }
    }

    /// <summary>A section's page numbering (w:pgNumType), the section counted from 0.</summary>
    public static void NumberPages(WordprocessingDocument word, int section, PageNumberType numbering)
    {
        //w:pgNumType goes before w:cols and what follows it in the schema.
        SectionProperties properties = word.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().ElementAt(section);
        OpenXmlElement? next = properties.ChildElements.FirstOrDefault(e => e is Columns or FormProtection or VerticalTextAlignmentOnPage or NoEndnote
            or TitlePage or TextDirection or BiDi or GutterOnRight or DocGrid or PrinterSettingsReference or SectionPropertiesChange);
        if (next != null)
        {
            next.InsertBeforeSelf(numbering);
        }
        else
        {
            properties.Append(numbering);
        }
    }
}
