using System.Text.Json;
using System.Text.RegularExpressions;
using DevExpress.XtraRichEdit.API.Native;
using McpOffice.Models;
using McpOffice.Services.Word;
using ModelContextProtocol;

namespace McpOffice.Tests.Word;

/// <summary>
/// heading / offset / maxChars on word_read_markdown and word_read_structured (WORD-004):
/// a long document has to reach the caller in parts, without losing or repeating anything.
/// </summary>
public class ReadScopeTests
{
    private static readonly WordDocumentService Service = new();

    private static string TwoParts() => TestWordDocuments.Create(document =>
    {
        TestWordDocuments.AppendParagraph(document, "Cover text");
        TestWordDocuments.AppendParagraph(document, "Part 1", "Heading 1");
        TestWordDocuments.AppendParagraph(document, "Intro one");
        TestWordDocuments.AppendParagraph(document, "Schema", "Heading 2");
        TestWordDocuments.AppendParagraph(document, "Schema one");
        TestWordDocuments.AppendParagraph(document, "Detail", "Heading 3");
        TestWordDocuments.AppendParagraph(document, "Detail one");
        TestWordDocuments.AppendParagraph(document, "Part 2", "Heading 1");
        TestWordDocuments.AppendParagraph(document, "Schema", "Heading 2");
        TestWordDocuments.AppendParagraph(document, "Schema two");
    });

    private static string LongDocument(int paragraphs) => TestWordDocuments.Create(document =>
    {
        for (var i = 0; i < paragraphs; i++)
        {
            TestWordDocuments.AppendParagraph(document, $"Paragraph {i} with some \"quoted\" text to fill it.");
        }
    });

    [Fact]
    public void Heading_returns_the_section_with_its_subsections_and_nothing_else()
    {
        var markdown = Service.ReadAsMarkdown(TwoParts(), heading: "Part 1");

        Assert.StartsWith("# Part 1", markdown);
        Assert.Contains("Schema one", markdown);
        Assert.Contains("Detail one", markdown);
        Assert.DoesNotContain("Cover text", markdown);
        Assert.DoesNotContain("Part 2", markdown);
        Assert.DoesNotContain("truncated", markdown);
    }

    [Theory]
    [InlineData("  part   1 ")]
    [InlineData("PART 1")]
    [InlineData("> Part 1")]
    public void Heading_ignores_case_and_extra_whitespace(string heading) =>
        Assert.StartsWith("# Part 1", Service.ReadAsMarkdown(TwoParts(), heading));

    [Fact]
    public void Repeated_heading_is_refused_and_its_path_selects_one()
    {
        var path = TwoParts();

        var ex = Assert.Throws<McpException>(() => Service.ReadAsMarkdown(path, heading: "Schema"));
        Assert.StartsWith("[heading_ambiguous]", ex.Message);
        Assert.Contains("> Part 1 > Schema", ex.Message);
        Assert.Contains("> Part 2 > Schema", ex.Message);

        var second = Service.ReadAsMarkdown(path, heading: "Part 2 > Schema");
        Assert.Contains("Schema two", second);
        Assert.DoesNotContain("Schema one", second);
    }

    [Fact]
    public void Top_level_heading_that_also_occurs_deeper_is_reachable_by_its_anchored_path()
    {
        var path = TestWordDocuments.Create(document =>
        {
            TestWordDocuments.AppendParagraph(document, "Results", "Heading 1");
            TestWordDocuments.AppendParagraph(document, "Top results");
            TestWordDocuments.AppendParagraph(document, "Part 2", "Heading 1");
            TestWordDocuments.AppendParagraph(document, "Results", "Heading 2");
            TestWordDocuments.AppendParagraph(document, "Deep results");
        });

        var ex = Assert.Throws<McpException>(() => Service.ReadAsMarkdown(path, heading: "Results"));
        Assert.StartsWith("[heading_ambiguous]", ex.Message);

        var top = Service.ReadAsMarkdown(path, heading: "> Results");
        Assert.Contains("Top results", top);
        Assert.DoesNotContain("Deep results", top);
    }

    [Fact]
    public void Unknown_heading_is_refused_by_both_readers()
    {
        var path = TwoParts();
        Assert.StartsWith("[heading_not_found]",
            Assert.Throws<McpException>(() => Service.ReadAsMarkdown(path, heading: "Part 3")).Message);
        Assert.StartsWith("[heading_not_found]",
            Assert.Throws<McpException>(() => Service.ReadStructured(path, heading: "Part 3")).Message);
    }

    [Fact]
    public void Markdown_parts_join_up_to_the_whole_text()
    {
        var path = LongDocument(60);
        var whole = Service.ReadAsMarkdown(path, maxChars: int.MaxValue);

        var joined = "";
        var offset = 0;
        var calls = 0;
        while (true)
        {
            Assert.True(++calls < 50, "no progress");
            var part = Service.ReadAsMarkdown(path, offset: offset, maxChars: 500);
            var note = Regex.Match(part, @"\n\n\[truncated: characters (\d+)-(\d+) of (\d+)\..*offset=(\d+)");
            if (!note.Success)
            {
                joined += part;
                break;
            }

            Assert.Equal(offset, int.Parse(note.Groups[1].Value));
            Assert.Equal(whole.Length, int.Parse(note.Groups[3].Value));
            var next = int.Parse(note.Groups[4].Value);
            Assert.InRange(next - offset, 1, 500);
            Assert.Equal(whole[offset..next].TrimEnd(), part[..note.Index]);
            joined += whole[offset..next];
            offset = next;
        }

        Assert.True(calls > 3);
        Assert.Equal(whole, joined);
    }

    [Fact]
    public void Section_parts_join_up_and_the_note_says_to_repeat_the_heading()
    {
        var path = TestWordDocuments.Create(document =>
        {
            for (var section = 1; section <= 3; section++)
            {
                TestWordDocuments.AppendParagraph(document, $"Section {section}", "Heading 1");
                for (var i = 0; i < 20; i++)
                {
                    TestWordDocuments.AppendParagraph(document, $"Text {section}.{i}");
                }
            }
        });
        var section2 = Service.ReadAsMarkdown(path, "Section 2");

        var first = Service.ReadAsMarkdown(path, "Section 2", maxChars: 100);
        var note = Regex.Match(first, @"Continue with the same heading and offset=(\d+)");
        Assert.True(note.Success, first);
        var next = int.Parse(note.Groups[1].Value);
        Assert.Equal(section2[next..], Service.ReadAsMarkdown(path, "Section 2", next));

        var items = Service.ReadStructured(path, "Section 2", maxChars: 200);
        var rest = Service.ReadStructured(path, "Section 2", items.NextOffset!.Value);
        Assert.Equal(21, items.Blocks.Count + rest.Blocks.Count);
        Assert.Equal(21, rest.TotalItems);
    }

    [Fact]
    public void Heading_that_itself_starts_with_the_anchor_is_found_by_its_text()
    {
        var path = TestWordDocuments.Create(document =>
        {
            TestWordDocuments.AppendParagraph(document, "10 mg/l", "Heading 1");
            TestWordDocuments.AppendParagraph(document, "At the limit");
            TestWordDocuments.AppendParagraph(document, "> 10 mg/l", "Heading 1");
            TestWordDocuments.AppendParagraph(document, "Above the limit");
        });

        var markdown = Service.ReadAsMarkdown(path, "> 10 mg/l");
        Assert.Contains("Above the limit", markdown);
        Assert.DoesNotContain("At the limit", markdown);
    }

    [Theory]
    [InlineData("aaaa\r\n\r\nbbbb\r\n\r\ncccc", 0, 18, 16)] // back to the paragraph break
    [InlineData("aaaaaaaaaa", 0, 4, 4)]                       // one long paragraph: hard cut
    [InlineData("aaaa", 0, 4, 4)]                             // fits exactly
    [InlineData("aaaa", 2, int.MaxValue, 4)]                  // no overflow on offset + maxChars
    [InlineData("a\U0001F600b", 0, 2, 1)]                     // never splits a surrogate pair
    [InlineData("\U0001F600b", 0, 1, 2)]                      // and still makes progress
    public void Cut_point(string text, int offset, int maxChars, int expected) =>
        Assert.Equal(expected, WordReadScope.CutPoint(text, offset, maxChars));

    [Fact]
    public void Structured_parts_join_up_to_the_whole_document_with_tables_in_their_own_section()
    {
        var path = TestWordDocuments.Create(document =>
        {
            for (var section = 1; section <= 3; section++)
            {
                TestWordDocuments.AppendParagraph(document, $"Section {section}", "Heading 1");
                for (var i = 0; i < 5; i++)
                {
                    TestWordDocuments.AppendParagraph(document, $"Text {section}.{i}");
                }

                var table = document.Tables.Create(document.Range.End, 1, 1);
                document.InsertText(table.Rows[0].Cells[0].ContentRange.Start, $"cell {section}");
                TestWordDocuments.AppendParagraph(document, $"After {section}");
            }
        });

        var whole = Service.ReadStructured(path, maxChars: int.MaxValue);
        Assert.False(whole.Truncated);
        Assert.Null(whole.NextOffset);
        Assert.Equal(whole.Blocks.Count + whole.Tables.Count, whole.TotalItems);
        Assert.Equal(3, whole.Tables.Count);
        Assert.Equal(3 * 7, whole.Blocks.Count); // heading, five texts, and the one right after the table

        var blocks = new List<Block>();
        var tables = new List<TableBlock>();
        int? offset = 0;
        var calls = 0;
        while (offset is not null)
        {
            Assert.True(++calls < 100, "no progress");
            var part = Service.ReadStructured(path, offset: offset.Value, maxChars: 300);
            Assert.Equal(part.NextOffset is not null, part.Truncated);
            blocks.AddRange(part.Blocks);
            tables.AddRange(part.Tables);
            offset = part.NextOffset;
        }

        Assert.True(calls > 3);
        Assert.Equal(JsonSerializer.Serialize(whole.Blocks), JsonSerializer.Serialize(blocks));
        Assert.Equal(JsonSerializer.Serialize(whole.Tables), JsonSerializer.Serialize(tables));

        var second = Service.ReadStructured(path, heading: "Section 2");
        Assert.Equal("Section 2", Assert.IsType<HeadingBlock>(second.Blocks[0]).Text);
        var own = Assert.Single(second.Tables);
        Assert.Equal("cell 2", own.Rows[0][0]);
        Assert.Equal(1, own.Index); // position in the document, not in the section
    }

    [Fact]
    public void Structured_result_stays_within_maxChars_as_serialized()
    {
        var part = Service.ReadStructured(LongDocument(200), maxChars: 5000);

        Assert.True(part.Truncated);
        var json = JsonSerializer.Serialize(part.Blocks, McpJsonUtilities.DefaultOptions);
        Assert.InRange(json.Length, 4000, 5000);
    }

    [Fact]
    public void Structured_item_larger_than_maxChars_is_still_returned()
    {
        var part = Service.ReadStructured(LongDocument(3), offset: 1, maxChars: 1);
        Assert.Single(part.Blocks);
        Assert.Equal(2, part.NextOffset);
    }

    [Fact]
    public void Bad_offset_and_maxChars_are_refused()
    {
        var path = LongDocument(3);
        Assert.StartsWith("[index_out_of_range]",
            Assert.Throws<McpException>(() => Service.ReadAsMarkdown(path, offset: 100000)).Message);
        Assert.StartsWith("[index_out_of_range]",
            Assert.Throws<McpException>(() => Service.ReadAsMarkdown(path, offset: -1)).Message);
        Assert.StartsWith("[index_out_of_range]",
            Assert.Throws<McpException>(() => Service.ReadStructured(path, offset: 100000)).Message);
        Assert.StartsWith("[invalid_operation]",
            Assert.Throws<McpException>(() => Service.ReadAsMarkdown(path, maxChars: 0)).Message);
        Assert.StartsWith("[invalid_operation]",
            Assert.Throws<McpException>(() => Service.ReadStructured(path, maxChars: 0)).Message);
    }

    [Fact]
    public void Empty_document_reads_as_empty()
    {
        var path = TestWordDocuments.Create((Document _) => { });
        Assert.Equal("", Service.ReadAsMarkdown(path));
        var structured = Service.ReadStructured(path);
        Assert.Empty(structured.Blocks);
        Assert.False(structured.Truncated);
    }

    [Fact]
    public void Convert_to_markdown_still_writes_the_whole_document()
    {
        var path = LongDocument(1500);
        var output = Path.ChangeExtension(path, ".md");
        Service.Convert(path, output, null);

        var text = File.ReadAllText(output);
        Assert.True(text.Length > WordReadScope.DefaultMaxChars);
        Assert.Contains("Paragraph 1499 ", text);
        Assert.DoesNotContain("[truncated", text);
    }
}
