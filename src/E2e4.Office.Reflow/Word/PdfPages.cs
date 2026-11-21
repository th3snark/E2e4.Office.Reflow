using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace E2e4.Office.Reflow.Word;

/// <summary>
/// Reads the text of each page of a PDF, so that markers placed in the document can be found on their pages.
/// </summary>
internal static class PdfPages
{
    /// <summary>The text of each page in order, the letters joined without spaces (markers are found within it).</summary>
    public static IReadOnlyList<string> ReadTexts(byte[] pdf)
    {
        using PdfDocument document = PdfDocument.Open(pdf);
        List<string> texts = [];
        foreach (Page page in document.GetPages())
        {
            texts.Add(string.Concat(page.Letters.Select(l => l.Value)));
        }
        return texts;
    }
}
