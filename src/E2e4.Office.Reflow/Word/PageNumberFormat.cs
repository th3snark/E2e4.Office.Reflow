using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace E2e4.Office.Reflow.Word;

/// <summary>
/// Writes a page number or count the way a field's <c>\*</c> format switches ask, as Word does: <c>ROMAN</c>, <c>roman</c>,
/// <c>ALPHABETIC</c>, <c>alphabetic</c>, <c>Arabic</c>, <c>ArabicDash</c>, <c>Ordinal</c>, <c>CardText</c>, <c>OrdText</c>, <c>Hex</c> and
/// <c>hex</c>, then the text switches <c>Upper</c>, <c>Lower</c>, <c>FirstCap</c> and <c>Caps</c>. <c>MERGEFORMAT</c> and
/// <c>CHARFORMAT</c> only keep formatting, so they are ignored.
/// </summary>
internal static partial class PageNumberFormat
{
    private static readonly string[] Ones =
    [
        "zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven", "twelve", "thirteen", "fourteen",
        "fifteen", "sixteen", "seventeen", "eighteen", "nineteen",
    ];

    private static readonly string[] Tens = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"];

    [GeneratedRegex(@"\\\*\s*(?:""(?<format>[^""]*)""|(?<format>[^\s\\""]+))")]
    private static partial Regex FormatSwitch();

    /// <summary>The number as the field's code formats it.</summary>
    /// <param name="value">The page number or count.</param>
    /// <param name="code">The field code, such as <c>PAGE \* ROMAN \* MERGEFORMAT</c>.</param>
    /// <param name="unsupported">The format switch that is not supported, if any; the number is then written in digits.</param>
    public static string Apply(int value, string code, out string? unsupported)
    {
        unsupported = null;
        string text = value.ToString(CultureInfo.InvariantCulture);
        foreach (Match match in FormatSwitch().Matches(code))
        {
            string format = match.Groups["format"].Value;
            switch (format)
            {
                //Word tells upper from lower case for these two.
                case "ROMAN":
                    text = Roman(value);
                    continue;
                case "roman":
                    text = Roman(value).ToLowerInvariant();
                    continue;
                case "ALPHABETIC":
                    text = Letters(value);
                    continue;
                case "alphabetic":
                    text = Letters(value).ToLowerInvariant();
                    continue;
                case "Hex":
                    text = value.ToString("X", CultureInfo.InvariantCulture);
                    continue;
                case "hex":
                    text = value.ToString("x", CultureInfo.InvariantCulture);
                    continue;
            }

            switch (format.ToUpperInvariant())
            {
                case "ARABIC":
                    text = value.ToString(CultureInfo.InvariantCulture);
                    break;
                case "ARABICDASH":
                    text = "- " + value.ToString(CultureInfo.InvariantCulture) + " -";
                    break;
                case "ORDINAL":
                    text = value.ToString(CultureInfo.InvariantCulture) + OrdinalSuffix(value);
                    break;
                case "CARDTEXT":
                    text = Cardinal(value);
                    break;
                case "ORDTEXT":
                    text = OrdinalWords(value);
                    break;
                case "UPPER":
                    text = text.ToUpperInvariant();
                    break;
                case "LOWER":
                    text = text.ToLowerInvariant();
                    break;
                case "FIRSTCAP":
                    text = text.Length == 0 ? text : char.ToUpperInvariant(text[0]) + text[1..];
                    break;
                case "CAPS":
                    text = CultureInfo.InvariantCulture.TextInfo.ToTitleCase(text);
                    break;
                case "MERGEFORMAT":
                case "CHARFORMAT":
                    break;
                default:
                    unsupported = format;
                    break;
            }
        }
        return text;
    }

    /// <summary>
    /// The <c>\*</c> switch that matches a section's page-number format (<c>w:pgNumType w:fmt</c>): null for plain digits, and
    /// <paramref name="supported"/> false for a format with no equivalent here (the numbers are then written in digits).
    /// </summary>
    public static string? FromSectionFormat(string? format, out bool supported)
    {
        supported = true;
        switch (format)
        {
            case null or "" or "decimal":
                return null;
            case "upperRoman":
                return "ROMAN";
            case "lowerRoman":
                return "roman";
            case "upperLetter":
                return "ALPHABETIC";
            case "lowerLetter":
                return "alphabetic";
            case "numberInDash":
                return "ArabicDash";
            case "ordinal":
                return "Ordinal";
            case "cardinalText":
                return "CardText";
            case "ordinalText":
                return "OrdText";
            case "hex":
                return "Hex";
            default:
                supported = false;
                return null;
        }
    }

    /// <summary>Applies the text switches of a field's code (<c>\* Upper</c>, <c>Lower</c>, <c>FirstCap</c> and <c>Caps</c>) to text.</summary>
    public static string ApplyCase(string text, string code)
    {
        foreach (Match match in FormatSwitch().Matches(code))
        {
            text = match.Groups["format"].Value.ToUpperInvariant() switch
            {
                "UPPER" => text.ToUpperInvariant(),
                "LOWER" => text.ToLowerInvariant(),
                "FIRSTCAP" => text.Length == 0 ? text : char.ToUpperInvariant(text[0]) + text[1..],
                "CAPS" => CultureInfo.InvariantCulture.TextInfo.ToTitleCase(text),
                _ => text,
            };
        }
        return text;
    }

    private static string Roman(int value)
    {
        if (value <= 0)
        {
            return value.ToString(CultureInfo.InvariantCulture);
        }
        (int Value, string Symbol)[] table = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")];
        StringBuilder text = new();
        foreach ((int number, string symbol) in table)
        {
            for (; value >= number; value -= number)
            {
                text.Append(symbol);
            }
        }
        return text.ToString();
    }

    //A to Z, then AA, BB and so on, as Word numbers with letters.
    private static string Letters(int value)
    {
        return value <= 0
            ? value.ToString(CultureInfo.InvariantCulture)
            : new string((char)('A' + ((value - 1) % 26)), ((value - 1) / 26) + 1);
    }

    private static string OrdinalSuffix(int value)
    {
        return (value % 100) switch
        {
            11 or 12 or 13 => "th",
            _ => (value % 10) switch
            {
                1 => "st",
                2 => "nd",
                3 => "rd",
                _ => "th",
            },
        };
    }

    private static string Cardinal(int value)
    {
        if (value < 0)
        {
            return "minus " + Cardinal(-value);
        }
        if (value < 20)
        {
            return Ones[value];
        }
        if (value < 100)
        {
            return Tens[value / 10] + (value % 10 == 0 ? string.Empty : "-" + Ones[value % 10]);
        }
        if (value < 1000)
        {
            return Ones[value / 100] + " hundred" + (value % 100 == 0 ? string.Empty : " and " + Cardinal(value % 100));
        }
        if (value < 1_000_000)
        {
            int rest = value % 1000;
            return Cardinal(value / 1000) + " thousand" + (rest == 0 ? string.Empty : (rest < 100 ? " and " : " ") + Cardinal(rest));
        }
        return value.ToString(CultureInfo.InvariantCulture);
    }

    //"twenty-one" becomes "twenty-first": only the last word changes.
    private static string OrdinalWords(int value)
    {
        string words = Cardinal(value);
        int last = words.LastIndexOfAny([' ', '-']) + 1;
        string word = words[last..];
        string ordinal = word switch
        {
            "one" => "first",
            "two" => "second",
            "three" => "third",
            "five" => "fifth",
            "eight" => "eighth",
            "nine" => "ninth",
            "twelve" => "twelfth",
            _ when word.EndsWith('y') => word[..^1] + "ieth",
            _ => word + "th",
        };
        return words[..last] + ordinal;
    }
}
