using System.Text.RegularExpressions;

using OpenXml.Wrappers.Word;

namespace E2e4.Office.Reflow.Word;

/// <summary>
/// The list numbers of the body's paragraphs, as the numbering switches of <c>STYLEREF</c> (and <c>REF</c>) show them in Word:
/// <c>\n</c> the number as it is displayed, <c>\w</c> in full context (every level, such as <c>1(a)(i)</c>), <c>\r</c> in context
/// relative to another paragraph (the levels the two share are left out), and <c>\t</c> without literal words such as "Chapter".
/// Trailing periods are dropped, as Word drops them. The wrapper works out each paragraph's number (<c>ListFormat</c>).
/// </summary>
internal sealed partial class ParagraphNumbers
{
    private sealed record Item(ListWrapper List, int Level, int Value, string Text, string Format);

    private readonly IReadOnlyList<ParagraphWrapper> _paragraphs;
    private Item?[]? _items;

    public ParagraphNumbers(IReadOnlyList<ParagraphWrapper> paragraphs)
    {
        _paragraphs = paragraphs;
    }

    [GeneratedRegex(@"%\d")]
    private static partial Regex Placeholder();

    [GeneratedRegex(@"\p{L}{2,}")]
    private static partial Regex Word();

    //Worked out once, the first time a number is asked for.
    private Item?[] Items()
    {
        if (_items == null)
        {
            _items = new Item?[_paragraphs.Count];
            for (int i = 0; i < _paragraphs.Count; i++)
            {
                ListFormatWrapper format = _paragraphs[i].Range.ListFormat;
                ListWrapper? list = format.List;
                if (list == null || format.ListString.Length == 0)
                {
                    continue;
                }
                int level = format.ListLevelNumber - 1;
                string levelFormat = format.ListTemplate?.ListLevels[level].NumberFormat ?? string.Empty;
                _items[i] = new Item(list, level, format.ListValue, format.ListString, levelFormat);
            }
        }
        return _items;
    }

    /// <summary>The number of paragraph <paramref name="index"/>; empty when it has none.</summary>
    /// <param name="index">The paragraph.</param>
    /// <param name="context">'n' as displayed, 'w' in full context, 'r' relative to <paramref name="relativeTo"/>.</param>
    /// <param name="relativeTo">The paragraph the field is in, for 'r'; -1 when none.</param>
    /// <param name="withoutWords">The <c>\t</c> switch: leave out literal words.</param>
    public string Number(int index, char context, int relativeTo, bool withoutWords)
    {
        Item?[] items = Items();
        Item? item = items[index];
        if (item == null)
        {
            return string.Empty;
        }

        //From the paragraph's own number, prepend each higher level's until a level's format already holds the first level (%1).
        List<(Item Item, int Index)> chain = [(item, index)];
        if (context != 'n')
        {
            int[] shared = context == 'r' ? Shared(items, index, relativeTo) : [];
            for (int level = item.Level - 1; level >= 0 && !chain[0].Item.Format.Contains("%1", StringComparison.Ordinal); level--)
            {
                int ancestor = Ancestor(items, index, item.List, level);
                if (ancestor < 0 || shared.Contains(level))
                {
                    break;
                }
                chain.Insert(0, (items[ancestor]!, ancestor));
            }
        }

        string text = string.Concat(chain.Select(c => c.Item.Text.Trim().TrimEnd('.')));
        if (withoutWords)
        {
            foreach (Match word in chain.SelectMany(c => Word().Matches(Placeholder().Replace(c.Item.Format, " "))).ToList())
            {
                text = text.Replace(word.Value, string.Empty, StringComparison.Ordinal);
            }
            text = Regex.Replace(text, @"\s+", " ").Trim();
        }
        return text;
    }

    //The nearest paragraph before index in the same list at the level.
    private static int Ancestor(Item?[] items, int index, ListWrapper list, int level)
    {
        for (int i = index - 1; i >= 0; i--)
        {
            if (items[i] is Item candidate && candidate.List == list && candidate.Level == level)
            {
                return i;
            }
        }
        return -1;
    }

    //The levels above the target's that the paragraph the field is in shares with it: same list, same number at each of them.
    private static int[] Shared(Item?[] items, int index, int relativeTo)
    {
        if (relativeTo < 0 || items[index] is not Item target || items[relativeTo] is not Item here || here.List != target.List)
        {
            return [];
        }
        List<int> shared = [];
        for (int level = 0; level < target.Level; level++)
        {
            int a = Ancestor(items, index, target.List, level);
            int b = here.Level == level ? relativeTo : Ancestor(items, relativeTo, target.List, level);
            if (a < 0 || a != b)
            {
                break;
            }
            shared.Add(level);
        }
        return [.. shared];
    }
}
