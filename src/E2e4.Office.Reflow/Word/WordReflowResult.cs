namespace E2e4.Office.Reflow.Word;

/// <summary>
/// The outcome of <see cref="WordReflower.ReflowAsync"/>.
/// </summary>
public sealed class WordReflowResult
{
    internal WordReflowResult(byte[] document, int conversions, bool stable, IReadOnlyList<string> warnings)
    {
        Document = document;
        Conversions = conversions;
        Stable = stable;
        Warnings = warnings;
    }

    /// <summary>The document with the results of its layout-dependent body fields filled in.</summary>
    public byte[] Document { get; }

    /// <summary>How many PDF conversions it took. Two is usual: one to measure, one to confirm that nothing moved.</summary>
    public int Conversions { get; }

    /// <summary>
    /// True if the last conversion confirmed every result. False if the results were still changing after the last pass allowed.
    /// </summary>
    public bool Stable { get; }

    /// <summary>What could not be filled in, or may not match Word, such as page numbering that restarts in a later section.</summary>
    public IReadOnlyList<string> Warnings { get; }
}
