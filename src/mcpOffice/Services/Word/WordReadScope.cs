using System.Text.RegularExpressions;

namespace McpOffice.Services.Word;

/// <summary>A heading and the document position where its paragraph starts.</summary>
internal sealed record WordHeading(int Level, string Text, int Start);

/// <summary>
/// Which part of a document a read returns: the section under a heading, and where a part that is
/// too long for one tool result is cut.
/// </summary>
internal static class WordReadScope
{
    /// <summary>
    /// Claude Code rejects a tool result somewhere between 30 KB and 59 KB (measured), so the
    /// default stays at the low end of that.
    /// </summary>
    public const int DefaultMaxChars = 30_000;

    private const string Separator = " > ";

    /// <summary>
    /// The range [Start, End) of the section under <paramref name="query"/>, up to the next heading
    /// of the same or a higher level. The query is a heading's text, or the end of its path
    /// ("Part 2 > Results"); a leading "> " anchors the path at the top level.
    /// </summary>
    public static (int Start, int End) FindSection(IReadOnlyList<WordHeading> headings, string? query)
    {
        if (string.IsNullOrWhiteSpace(query))
        {
            return (0, int.MaxValue);
        }

        var wanted = Normalize(query);
        var anchored = wanted.StartsWith("> ", StringComparison.Ordinal)
            && !headings.Any(h => Normalize(h.Text).Equals(wanted, StringComparison.OrdinalIgnoreCase));
        wanted = anchored ? " " + wanted : Separator + wanted;

        var paths = BuildPaths(headings);
        var hits = Enumerable.Range(0, headings.Count)
            .Where(i => anchored
                ? paths[i].Equals(wanted, StringComparison.OrdinalIgnoreCase)
                : paths[i].EndsWith(wanted, StringComparison.OrdinalIgnoreCase))
            .ToList();

        if (hits.Count == 0)
        {
            throw ToolError.HeadingNotFound(query);
        }

        if (hits.Count > 1)
        {
            throw ToolError.HeadingAmbiguous(query, hits.Select(i => paths[i].Trim()).ToList());
        }

        var hit = hits[0];
        var next = headings.Skip(hit + 1).FirstOrDefault(h => h.Level <= headings[hit].Level);
        return (headings[hit].Start, next?.Start ?? int.MaxValue);
    }

    /// <summary>
    /// Where the part starting at <paramref name="offset"/> ends: after the last paragraph that fits
    /// in <paramref name="maxChars"/>, or in the middle of a paragraph longer than that.
    /// </summary>
    public static int CutPoint(string text, int offset, int maxChars)
    {
        if (text.Length - offset <= maxChars)
        {
            return text.Length;
        }

        var end = offset + maxChars;
        var paragraphBreak = Environment.NewLine + Environment.NewLine;
        var lastBreak = text.LastIndexOf(paragraphBreak, end - 1, maxChars, StringComparison.Ordinal);
        if (lastBreak > offset)
        {
            return lastBreak + paragraphBreak.Length;
        }

        if (char.IsHighSurrogate(text[end - 1]))
        {
            end += end - 1 > offset ? -1 : 1;
        }

        return end;
    }

    public static void RequireValid(int offset, int maxChars, int total)
    {
        if (maxChars < 1)
        {
            throw ToolError.InvalidOperation("maxChars", "must be at least 1");
        }

        if (offset < 0 || offset > total)
        {
            throw ToolError.IndexOutOfRange(offset, total);
        }
    }

    private static List<string> BuildPaths(IReadOnlyList<WordHeading> headings)
    {
        var paths = new List<string>(headings.Count);
        var ancestors = new Stack<(int Level, string Path)>();
        foreach (var heading in headings)
        {
            while (ancestors.Count > 0 && ancestors.Peek().Level >= heading.Level)
            {
                ancestors.Pop();
            }

            var parent = ancestors.Count > 0 ? ancestors.Peek().Path : "";
            var path = parent + Separator + Normalize(heading.Text);
            ancestors.Push((heading.Level, path));
            paths.Add(path);
        }

        return paths;
    }

    private static string Normalize(string text) => Regex.Replace(text.Trim(), @"\s+", " ");
}
