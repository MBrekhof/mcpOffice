namespace McpOffice.Models;

/// <summary>
/// Result of pdf_ocr_text. <paramref name="Truncated"/> is true when maxPages stopped the run before
/// every requested page was read.
/// </summary>
public sealed record PdfOcrResult(
    int PageCount,
    IReadOnlyList<PdfOcrPage> Pages,
    bool Truncated);

/// <summary>
/// One recognised page. <paramref name="MinConfidence"/> is that of the least certain word, null on
/// a page without words; <paramref name="LowConfidenceWords"/> holds the words to double-check, least
/// certain first.
/// </summary>
public sealed record PdfOcrPage(
    int PageNumber,
    string Text,
    int CharCount,
    double? MinConfidence,
    IReadOnlyList<string> LowConfidenceWords);
