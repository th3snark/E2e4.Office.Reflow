using E2e4.Office.Reflow.Word;

namespace E2e4.Office.Reflow.Test;

public sealed class PageNumberFormatTest
{
    [Theory]
    [InlineData(7, "PAGE", "7")]
    [InlineData(7, "PAGE \\* MERGEFORMAT", "7")]
    [InlineData(1994, "PAGE \\* ROMAN", "MCMXCIV")]
    [InlineData(4, "PAGE \\* roman", "iv")]
    [InlineData(4, "PAGE \\* \"ROMAN\"", "IV")]
    [InlineData(4, "PAGE \\* ROMAN \\* Lower", "iv")]
    [InlineData(3, "PAGE \\* ALPHABETIC", "C")]
    [InlineData(28, "PAGE \\* ALPHABETIC", "BB")]
    [InlineData(28, "PAGE \\* alphabetic", "bb")]
    [InlineData(7, "PAGE \\* Arabic", "7")]
    [InlineData(7, "PAGE \\* ArabicDash", "- 7 -")]
    [InlineData(1, "PAGE \\* Ordinal", "1st")]
    [InlineData(11, "PAGE \\* Ordinal", "11th")]
    [InlineData(22, "PAGE \\* Ordinal", "22nd")]
    [InlineData(103, "PAGE \\* Ordinal", "103rd")]
    [InlineData(21, "PAGE \\* CardText", "twenty-one")]
    [InlineData(115, "PAGE \\* CardText", "one hundred and fifteen")]
    [InlineData(2005, "PAGE \\* CardText", "two thousand and five")]
    [InlineData(21, "PAGE \\* CardText \\* Caps", "Twenty-One")]
    [InlineData(3, "PAGE \\* CardText \\* Upper", "THREE")]
    [InlineData(21, "PAGE \\* OrdText", "twenty-first")]
    [InlineData(12, "PAGE \\* OrdText", "twelfth")]
    [InlineData(40, "PAGE \\* OrdText", "fortieth")]
    [InlineData(100, "PAGE \\* OrdText \\* FirstCap", "One hundredth")]
    [InlineData(255, "PAGE \\* Hex", "FF")]
    [InlineData(255, "PAGE \\* hex", "ff")]
    public void Apply_FormatsAsWordDoes(int value, string code, string expected)
    {
        Assert.Equal(expected, PageNumberFormat.Apply(value, code, out string? unsupported));
        Assert.Null(unsupported);
    }

    [Fact]
    public void Apply_ReportsAFormatItDoesNotSupportAndWritesDigits()
    {
        Assert.Equal("12", PageNumberFormat.Apply(12, "NUMPAGES \\* DollarText", out string? unsupported));
        Assert.Equal("DollarText", unsupported);
    }
}
