namespace McpOffice.Models;

/// <summary>
/// Result of excel_find. <paramref name="TotalMatches"/> counts every hit, also those left out of
/// <paramref name="Matches"/> when maxResults set <paramref name="Truncated"/>.
/// </summary>
public sealed record ExcelFindResult(
    IReadOnlyList<ExcelFindMatch> Matches,
    int TotalMatches,
    bool Truncated);

/// <summary>One matching cell. A text or formula longer than 200 characters is cut and ends in "…".</summary>
public sealed record ExcelFindMatch(
    string Sheet,
    string Address,
    object? Value,
    string? Formula);
