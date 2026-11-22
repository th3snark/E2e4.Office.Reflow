using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

using E2e4.Office.Reflow.Word;

using OpenXml.Wrappers.Word;

namespace E2e4.Office.Reflow.Test;

/// <summary>
/// Section page numbering (restarts and formats), PAGEREF \p, STYLEREF in the body, and fields in text boxes.
/// </summary>
public sealed class WordReflowerNumberingTest
{
    private readonly FakePaginator _renderer = new();

    private static List<string> ResultsOf(byte[] document)
    {
        using MemoryStream stream = new(document);
        using WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Open(stream, false);
        return [.. d.Fields.Select(f => f.Result.Text)];
    }

    private static void AddField(RangeWrapper range, string text, string code)
    {
        range.InsertAfter(text);
        range.Fields.Add(range, code).Result.Text = "?";
    }

    private static void PageBreak(WordprocessingDocumentWrapper d)
    {
        d.Paragraphs.Add().Range.InsertBreak(BreakType.PageBreak);
    }

    private static byte[] Build(Action<WordprocessingDocumentWrapper> build)
    {
        using MemoryStream stream = new();
        using (WordprocessingDocumentWrapper d = WordprocessingDocumentWrapper.Create(stream, true, false))
        {
            build(d);
        }
        return stream.ToArray();
    }

    //Sets a section's page numbering (w:pgNumType) as Word saves it.
    private static byte[] Number(byte[] document, int section, int? start, NumberFormatValues? format)
    {
        using MemoryStream stream = new();
        stream.Write(document);
        using (WordprocessingDocument word = WordprocessingDocument.Open(stream, true))
        {
            SectionProperties properties = word.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().ElementAt(section);
            PageNumberType numbering = new();
            if (start != null)
            {
                numbering.Start = start;
            }
            if (format != null)
            {
                numbering.Format = format;
            }
            properties.Append(numbering);
        }
        return stream.ToArray();
    }

    //Front matter numbered i, ii (section 1, pages 1 and 2), then the body restarting at 1 (section 2, pages 3 to 5, so 1 to 3).
    [Fact]
    public async Task Reflow_NumbersPagesAsTheirSectionsDo()
    {
        byte[] document = Build(d =>
        {
            ParagraphWrapper front = d.Paragraphs[0];
            front.Range.Text = string.Empty;
            AddField(front.Range, "Front page ", "PAGE");
            AddField(front.Range, "; the target is on page ", "PAGEREF Target");
            AddField(front.Range, "; pages: ", "NUMPAGES");
            PageBreak(d);
            ParagraphWrapper second = d.Paragraphs.Add();
            second.Range.Text = string.Empty;
            AddField(second.Range, "In digits: ", "PAGE \\* Arabic");

            ParagraphWrapper body = d.Paragraphs.Add();
            body.Range.Text = string.Empty;
            AddField(body.Range, "Body page ", "PAGE");
            AddField(body.Range, " of ", "SECTIONPAGES");
            PageBreak(d);
            ParagraphWrapper target = d.Paragraphs.Add();
            target.Range.Text = "The target";
            d.Bookmarks.Add("Target", target.Range);
            PageBreak(d);
            ParagraphWrapper end = d.Paragraphs.Add();
            end.Range.Text = string.Empty;
            AddField(end.Range, "Last page ", "PAGE");
            d.Sections.Add(body.Range, SectionStart.NewPage);
        });
        document = Number(document, 0, null, NumberFormatValues.LowerRoman);
        document = Number(document, 1, 1, NumberFormatValues.Decimal);

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "numbered.docx");

        Assert.Equal(["i", "2", "5", "2", "1", "3", "3"], ResultsOf(result.Document));
        Assert.Empty(result.Warnings);
    }

    [Fact]
    public async Task Reflow_CarriesNumberingOnIntoASectionThatOnlyReformatsIt()
    {
        byte[] document = Build(d =>
        {
            d.Paragraphs[0].Range.Text = "Page 1";
            PageBreak(d);
            d.Paragraphs.Add().Range.Text = "Page 2";
            ParagraphWrapper appendix = d.Paragraphs.Add();
            appendix.Range.Text = string.Empty;
            AddField(appendix.Range, "Appendix page ", "PAGE");
            d.Sections.Add(appendix.Range, SectionStart.NewPage);
        });
        document = Number(document, 1, null, NumberFormatValues.UpperRoman);

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "appendix.docx");

        Assert.Equal(["III"], ResultsOf(result.Document));
    }

    [Fact]
    public async Task Reflow_StartsAtTheRestartOfASingleSection()
    {
        byte[] document = Build(d =>
        {
            d.Paragraphs[0].Range.Text = string.Empty;
            AddField(d.Paragraphs[0].Range, "Page ", "PAGE");
            PageBreak(d);
            ParagraphWrapper next = d.Paragraphs.Add();
            next.Range.Text = string.Empty;
            AddField(next.Range, "Page ", "PAGE");
        });
        document = Number(document, 0, 5, null);

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "chapter.docx");

        Assert.Equal(["5", "6"], ResultsOf(result.Document));
    }

    [Fact]
    public async Task Reflow_WarnsAboutASectionFormatItCannotWrite()
    {
        byte[] document = Build(d =>
        {
            d.Paragraphs[0].Range.Text = string.Empty;
            AddField(d.Paragraphs[0].Range, "Page ", "PAGE");
        });
        document = Number(document, 0, null, NumberFormatValues.ChineseCounting);

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "chinese.docx");

        Assert.Equal(["1"], ResultsOf(result.Document));
        Assert.Equal(["Section 1 numbers its pages as chineseCounting, which is not supported; those page numbers are written in digits."], result.Warnings);
    }

    //Page 1: First, "PAGEREF First \p", "PAGEREF Second \p", Second; page 2: "PAGEREF First \p".
    [Fact]
    public async Task Reflow_WritesAboveBelowOrThePageForPageRefP()
    {
        byte[] document = Build(d =>
        {
            ParagraphWrapper first = d.Paragraphs[0];
            first.Range.Text = "First";
            d.Bookmarks.Add("First", first.Range);
            ParagraphWrapper references = d.Paragraphs.Add();
            references.Range.Text = string.Empty;
            AddField(references.Range, "First is ", "PAGEREF First \\p");
            AddField(references.Range, "; second is ", "PAGEREF Second \\p");
            ParagraphWrapper second = d.Paragraphs.Add();
            second.Range.Text = "Second";
            d.Bookmarks.Add("Second", second.Range);
            PageBreak(d);
            ParagraphWrapper later = d.Paragraphs.Add();
            later.Range.Text = string.Empty;
            AddField(later.Range, "First is ", "PAGEREF First \\p \\h");
        });

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "relative.docx");

        Assert.Equal(["above", "below", "on page 1"], ResultsOf(result.Document));
        Assert.Empty(result.Warnings);
    }

    [Fact]
    public async Task Reflow_FillsInStyleRefFromTheNearestParagraphWithoutConverting()
    {
        byte[] document = Build(d =>
        {
            ParagraphWrapper before = d.Paragraphs[0];
            before.Range.Text = string.Empty;
            AddField(before.Range, "Before any heading: ", "STYLEREF \"Heading 1\"");
            foreach (string chapter in new[] { "Chapter One", "Chapter Two" })
            {
                ParagraphWrapper heading = d.Paragraphs.Add();
                heading.Range.Text = chapter;
                heading.Style = "Heading 1";
            }
            ParagraphWrapper after = d.Paragraphs.Add();
            after.Range.Text = string.Empty;
            AddField(after.Range, "In: ", "STYLEREF Heading1 \\* Upper");
            AddField(after.Range, "; not numbered: ", "STYLEREF \"Heading 1\" \\n");
            AddField(after.Range, "; missing: ", "STYLEREF \"Heading 7\"");
        });

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "styleref.docx");

        Assert.Equal(["Chapter One", "CHAPTER TWO", string.Empty, "?"], ResultsOf(result.Document));
        Assert.Equal(0, result.Conversions);
        Assert.Equal(0, _renderer.Conversions);
        Assert.Equal(["STYLEREF \"Heading 7\": no paragraph has that style; it is left as it is."], result.Warnings);
    }

    //A list numbered "Chapter 1", then "(a)", then "(i)" (each level's own format), on Heading 1, 2 and 3 paragraphs.
    private static byte[] Numbered(byte[] document, params (string Text, int Level)[] items)
    {
        using MemoryStream stream = new();
        stream.Write(document);
        using (WordprocessingDocument word = WordprocessingDocument.Open(stream, true))
        {
            MainDocumentPart main = word.MainDocumentPart!;
            NumberingDefinitionsPart part = main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>();
            (string Text, NumberFormatValues Format)[] levels = [("Chapter %1", NumberFormatValues.Decimal), ("(%2)", NumberFormatValues.LowerLetter), ("(%3)", NumberFormatValues.LowerRoman)];
            AbstractNum list = new() { AbstractNumberId = 7 };
            for (int level = 0; level < levels.Length; level++)
            {
                list.Append(new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = levels[level].Format }, new LevelText { Val = levels[level].Text })
                { LevelIndex = level });
            }
            part.Numbering = new Numbering(list, new NumberingInstance(new AbstractNumId { Val = 7 }) { NumberID = 3 });
            foreach (Paragraph paragraph in main.Document!.Body!.Elements<Paragraph>())
            {
                string text = string.Concat(paragraph.Descendants<Text>().Select(t => t.Text));
                foreach ((string itemText, int itemLevel) in items.Where(i => text.StartsWith(i.Text, StringComparison.Ordinal)))
                {
                    ParagraphProperties properties = paragraph.ParagraphProperties ?? paragraph.PrependChild(new ParagraphProperties());
                    properties.Append(new NumberingProperties(new NumberingLevelReference { Val = itemLevel }, new NumberingId { Val = 3 }));
                }
            }
        }
        return stream.ToArray();
    }

    //Page 1: a PAGE before any chapter, then chapter 1 (Heading 1, numbered "Chapter 1") and a PAGE; page 2: a PAGE and the bookmark
    //Target; page 3: chapter 2, a PAGE, a PAGEREF to Target, an XE entry and the index. Page numbers carry the chapter number, after an en
    //dash (w:chapStyle 1, w:chapSep enDash).
    [Fact]
    public async Task Reflow_PutsTheChapterNumberInPageNumbers()
    {
        byte[] document = Build(d =>
        {
            ParagraphWrapper preface = d.Paragraphs[0];
            preface.Range.Text = string.Empty;
            AddField(preface.Range, "Preface ", "PAGE");
            ParagraphWrapper intro = d.Paragraphs.Add();
            intro.Range.Text = "Intro";
            intro.Style = "Heading 1";
            ParagraphWrapper first = d.Paragraphs.Add();
            first.Range.Text = string.Empty;
            AddField(first.Range, "Page ", "PAGE");
            PageBreak(d);
            ParagraphWrapper second = d.Paragraphs.Add();
            second.Range.Text = "Target";
            d.Bookmarks.Add("Target", second.Range);
            AddField(second.Range, " page ", "PAGE");
            PageBreak(d);
            ParagraphWrapper chapter = d.Paragraphs.Add();
            chapter.Range.Text = "Second";
            chapter.Style = "Heading 1";
            ParagraphWrapper third = d.Paragraphs.Add();
            third.Range.Text = "Apples";
            d.Fields.Add(third.Range, "XE \"Apple\"");
            AddField(third.Range, " page ", "PAGE");
            AddField(third.Range, "; target on ", "PAGEREF Target");
            ParagraphWrapper index = d.Paragraphs.Add();
            index.Range.Text = string.Empty;
            d.Fields.Add(index.Range, "INDEX").Result.Text = "?";
        });
        document = Numbered(document, ("Intro", 0), ("Second", 0));
        using (MemoryStream stream = new())
        {
            stream.Write(document);
            using (WordprocessingDocument word = WordprocessingDocument.Open(stream, true))
            {
                word.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Single()
                    .Append(new PageNumberType { ChapterStyle = 1, ChapterSeparator = ChapterSeparatorValues.EnDash });
            }
            document = stream.ToArray();
        }

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "chapters.docx");

        Assert.Equal(["1", "1–1", "1–2", "2–3", "1–2"], ResultsOf(result.Document).Where(r => r.Length > 0 && r != "?").Take(5));
        Assert.Equal(["Page numbers in section 1 include the chapter number, but no numbered Heading 1 comes before some of them; those have none."],
            result.Warnings);
        using MemoryStream output = new(result.Document);
        using WordprocessingDocument reflowed = WordprocessingDocument.Open(output, false);
        Assert.Contains(reflowed.MainDocumentPart!.Document!.Body!.Elements<Paragraph>(),
            p => string.Concat(p.Descendants<Text>().Select(t => t.Text)) == "Apple, 2–3");
    }

    [Fact]
    public async Task Reflow_WritesStyleRefNumbersInEachContext()
    {
        byte[] document = Build(d =>
        {
            foreach ((string text, string style) in new[] { ("Intro", "Heading 1"), ("Alpha", "Heading 2"), ("Beta", "Heading 2"), ("Gamma", "Heading 3") })
            {
                ParagraphWrapper heading = d.Paragraphs.Count == 1 && d.Paragraphs[0].Range.Text.Trim().Length == 0 ? d.Paragraphs[0] : d.Paragraphs.Add();
                heading.Range.Text = text;
                heading.Style = style;
            }
            ParagraphWrapper plain = d.Paragraphs.Add();
            plain.Range.Text = "Plain:";
            AddField(plain.Range, " full ", "STYLEREF \"Heading 3\" \\w");
            AddField(plain.Range, "; no words ", "STYLEREF \"Heading 3\" \\w \\t");
            AddField(plain.Range, "; no context ", "STYLEREF \"Heading 3\" \\n");
            AddField(plain.Range, "; position ", "STYLEREF \"Heading 1\" \\n \\p");
            ParagraphWrapper delta = d.Paragraphs.Add();
            delta.Range.Text = "Delta:";
            AddField(delta.Range, " relative ", "STYLEREF \"Heading 3\" \\r");
        });
        document = Numbered(document, ("Intro", 0), ("Alpha", 1), ("Beta", 1), ("Gamma", 2), ("Delta", 1));

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "numbers.docx");

        Assert.Equal(["Chapter 1(b)(i)", "1(b)(i)", "(i)", "Chapter 1 above", "(b)(i)"], ResultsOf(result.Document));
        Assert.Empty(result.Warnings);
    }

    [Fact]
    public async Task Reflow_FillsInFieldsInTextBoxes()
    {
        byte[] document = Build(d =>
        {
            d.Paragraphs[0].Range.Text = "Page one.";
            PageBreak(d);
            ParagraphWrapper two = d.Paragraphs.Add();
            two.Range.Text = "Page two.";
            ShapeWrapper box = d.Shapes.AddTextbox(TextOrientation.Horizontal, 100, 300, 200, 60, two.Range);
            box.TextFrame.TextRange.Text = "Box:";
            //The paragraph's range: the wrapper (1.9.0) cannot add a field to the whole text range (E2e4.OpenXml.Wrappers issue #89).
            AddField(box.TextFrame.TextRange.Paragraphs[0].Range, " page ", "PAGE");
        });

        WordReflowResult result = await new WordReflower(_renderer).ReflowAsync(document, "textbox.docx");

        Assert.Equal(["2"], ResultsOf(result.Document));
        Assert.Empty(result.Warnings);
    }
}
