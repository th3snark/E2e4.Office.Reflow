using System.Text;

namespace E2e4.Office.Reflow.Word;

/// <summary>Where one <c>XE</c> field landed: the page number to print (or a range), and the physical page, for sorting.</summary>
internal sealed record IndexOccurrence(int FieldIndex, string Code, int Page, string Number, string? EndNumber);

/// <summary>
/// What the marking pass needs from an <c>XE</c> field. The index itself is built by E2e4.OpenXml.Wrappers (<c>IndexWrapper.Update</c>),
/// which is given the page number of each <c>XE</c> field and of each end of an <c>XE \r</c> bookmark.
/// </summary>
internal static class WordIndex
{
    /// <summary>The bookmark of an <c>XE</c> field's <c>\r</c> switch, or null.</summary>
    public static string? RangeBookmark(string xeCode)
    {
        List<(bool Switch, string Value)> tokens = Tokens(xeCode);
        for (int t = 0; t < tokens.Count - 1; t++)
        {
            if (tokens[t].Switch && tokens[t].Value == "r" && !tokens[t + 1].Switch)
            {
                return tokens[t + 1].Value;
            }
        }
        return null;
    }

    //A field code's words and switches after its name. A quoted word may hold \" for a quote and \\ for a backslash.
    private static List<(bool Switch, string Value)> Tokens(string code)
    {
        List<(bool Switch, string Value)> tokens = [];
        int i = 0;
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
        return tokens;
    }
}
