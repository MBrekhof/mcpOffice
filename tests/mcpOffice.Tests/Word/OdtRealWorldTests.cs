using McpOffice.Services.Word;

namespace McpOffice.Tests.Word;

/// <summary>
/// Gated benchmark against a real Word-exported .odt (1.7 MB, Dutch-language manual with
/// headings, numbered lists, tables and images). Skips when the file is absent, like
/// <c>Excel/Vba/AirSampleAnalysisTests</c>. The bar is meaning, not styling: an agent must
/// be able to answer questions about the document from what these tools return.
/// </summary>
public class OdtRealWorldTests
{
    private const string SamplePath =
        @"C:\Projects\WLNCentral\rewab\20221220 Handleiding Risicogestuurd monitoren.odt";

    private static bool SampleMissing => !File.Exists(SamplePath);

    [Fact]
    public void Real_word_exported_odt_yields_an_outline()
    {
        if (SampleMissing)
        {
            return;
        }

        var nodes = new WordDocumentService().GetOutline(SamplePath);

        Assert.NotEmpty(nodes);
        Assert.All(nodes, node => Assert.False(string.IsNullOrWhiteSpace(node.Text)));
        // No heading in this document is numbered by hand, so any leading "1." would be
        // the unresolved label the ODT import renders into the text.
        Assert.All(nodes, node => Assert.DoesNotMatch(@"^\d+(\.\d+)*\.", node.Text));
    }

    [Fact]
    public void Real_word_exported_odt_yields_readable_markdown()
    {
        if (SampleMissing)
        {
            return;
        }

        var markdown = new WordDocumentService().ReadAsMarkdown(SamplePath);

        Assert.True(markdown.Length > 1000, $"expected substantial text, got {markdown.Length} chars");
        Assert.Contains("# ", markdown);
    }

    /// <summary>76,541 characters as one text, which Claude Code refuses (WORD-004).</summary>
    [Fact]
    public void Real_word_exported_odt_can_be_read_in_full_by_section()
    {
        if (SampleMissing)
        {
            return;
        }

        var service = new WordDocumentService();
        var whole = service.ReadAsMarkdown(SamplePath, maxChars: int.MaxValue);
        Assert.True(whole.Length > WordReadScope.DefaultMaxChars);

        var firstPart = service.ReadAsMarkdown(SamplePath);
        Assert.InRange(firstPart.Length, 1000, WordReadScope.DefaultMaxChars + 200);
        Assert.Contains("[truncated: characters 0-", firstPart);

        var sections = service.GetOutline(SamplePath)
            .Where(node => node.Level == 1)
            .Select(node => service.ReadAsMarkdown(SamplePath, node.Text, maxChars: int.MaxValue));
        var joined = string.Join(Environment.NewLine + Environment.NewLine, sections);
        Assert.Equal(whole[whole.IndexOf("# ", StringComparison.Ordinal)..], joined);
    }

    [Fact]
    public void Real_word_exported_odt_yields_structured_blocks_and_tables()
    {
        if (SampleMissing)
        {
            return;
        }

        var structured = new WordDocumentService().ReadStructured(SamplePath);

        Assert.NotEmpty(structured.Blocks);
        Assert.All(
            structured.Tables,
            table => Assert.All(table.Rows, row => Assert.NotEmpty(row)));
    }
}
