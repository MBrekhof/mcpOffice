namespace McpOffice.Models;

/// <summary>
/// Result of word_read_structured. Blocks and tables count together as items, in document order:
/// <paramref name="TotalItems"/> is their number in the document or section that was asked for, and
/// <paramref name="NextOffset"/> is the item to continue from when <paramref name="Truncated"/>.
/// </summary>
public sealed record StructuredDocument(
    IReadOnlyList<Block> Blocks,
    IReadOnlyList<TableBlock> Tables,
    IReadOnlyList<ImageRef> Images,
    DocumentMetadata Properties,
    int TotalItems,
    bool Truncated,
    int? NextOffset);
