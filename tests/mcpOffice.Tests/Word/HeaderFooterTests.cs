using DevExpress.XtraRichEdit;
using DevExpress.XtraRichEdit.API.Native;
using McpOffice.Services.Word;
using ModelContextProtocol;

namespace McpOffice.Tests.Word;

public class HeaderFooterTests
{
    [Fact]
    public void MailMerge_fills_tokens_in_headers_and_footers()
    {
        var template = CreateTemplate();
        var output = Path.ChangeExtension(template, ".out.docx");
        try
        {
            new WordDocumentService().MailMerge(template, output, """{"name":"Ada","ref":"R-42","page":"1"}""");

            Assert.Equal("Ref R-42|Dear Ada|Page 1", ReadAll(output));
        }
        finally { File.Delete(template); File.Delete(output); }
    }

    [Fact]
    public void MailMerge_reports_a_missing_token_that_only_the_header_uses()
    {
        var template = CreateTemplate();
        var output = Path.ChangeExtension(template, ".out.docx");
        try
        {
            var ex = Assert.Throws<McpException>(() => new WordDocumentService().MailMerge(template, output, """{"name":"Ada","page":"1"}"""));
            Assert.Contains("merge_field_missing", ex.Message);
            Assert.Contains("ref", ex.Message);
        }
        finally { File.Delete(template); File.Delete(output); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FindReplace_reaches_every_part_once(bool useRegex)
    {
        var path = Path.Combine(Path.GetTempPath(), $"mcpoffice-parts-{Guid.NewGuid():N}.docx");
        using (var server = new RichEditDocumentServer())
        {
            var document = server.Document;
            document.AppendText("old body");
            AddNote(document.Footnotes, document.Range.End, "old footnote");
            AddNote(document.Endnotes, document.Range.End, "old endnote");
            document.Shapes.InsertTextBox(document.Range.Start).ShapeFormat.TextBox.Document.AppendText("old box");

            var first = document.Sections[0];
            first.DifferentFirstPage = true;
            foreach (var type in new[] { HeaderFooterType.Primary, HeaderFooterType.First })
            {
                var header = first.BeginUpdateHeader(type);
                header.AppendText("old header");
                first.EndUpdateHeader(header);
            }

            // The second section shows the first one's header: one text, not two.
            document.AppendSection().LinkHeaderToPrevious(HeaderFooterType.Primary);
            server.SaveDocument(path, DocumentFormat.OpenXml);
        }

        try
        {
            var service = new WordDocumentService();

            // The replacement contains the search text, so a part visited twice shows up in the count.
            Assert.Equal(6, service.FindReplace(path, "old", "older", useRegex, matchCase: false).Replacements);
            Assert.Equal(0, service.FindReplace(path, "olderer", "x", useRegex: false, matchCase: false).Replacements);
            Assert.Equal(6, service.FindReplace(path, "older", "new", useRegex, matchCase: false).Replacements);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void FindReplace_leaves_a_document_without_headers_without_headers()
    {
        var path = Path.Combine(Path.GetTempPath(), $"mcpoffice-plain-{Guid.NewGuid():N}.docx");
        try
        {
            var service = new WordDocumentService();
            service.CreateFromMarkdown(path, "old text", overwrite: false);

            Assert.Equal(1, service.FindReplace(path, "old", "new", useRegex: false, matchCase: false).Replacements);

            using var server = new RichEditDocumentServer();
            server.LoadDocument(path);
            Assert.False(server.Document.Sections[0].HasHeader(HeaderFooterType.Primary));
            Assert.False(server.Document.Sections[0].HasFooter(HeaderFooterType.Primary));
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void FindReplace_keeps_the_number_of_a_footnote()
    {
        var path = Path.Combine(Path.GetTempPath(), $"mcpoffice-note-{Guid.NewGuid():N}.docx");
        try
        {
            using (var server = new RichEditDocumentServer())
            {
                server.Document.AppendText("body");
                AddNote(server.Document.Footnotes, server.Document.Range.End, "see table 7");
                server.SaveDocument(path, DocumentFormat.OpenXml);
            }

            var service = new WordDocumentService();
            var before = NoteText(path);
            Assert.EndsWith("see table 7", before);
            var mark = before[..^"see table 7".Length].Trim();
            Assert.NotEmpty(mark);

            Assert.Equal(1, service.FindReplace(path, @"\d+", "9", useRegex: true, matchCase: false).Replacements);
            Assert.Equal(before.Replace('7', '9'), NoteText(path));

            service.FindReplace(path, ".*see table 9", "X", useRegex: true, matchCase: false);
            Assert.Equal(mark + "X", NoteText(path));
        }
        finally { File.Delete(path); }

        static string NoteText(string path)
        {
            using var server = new RichEditDocumentServer();
            server.LoadDocument(path);
            var note = Assert.Single(server.Document.Footnotes);
            var content = note.BeginUpdate();
            var text = content.GetText(content.Range).TrimEnd();
            note.EndUpdate(content);
            return text;
        }
    }

    [Fact]
    public void MailMerge_ignores_a_first_page_header_that_is_switched_off()
    {
        var template = Path.Combine(Path.GetTempPath(), $"mcpoffice-off-{Guid.NewGuid():N}.docx");
        var output = Path.ChangeExtension(template, ".out.docx");
        try
        {
            using (var server = new RichEditDocumentServer())
            {
                server.Document.AppendText("Dear {{name}}");
                var section = server.Document.Sections[0];
                var header = section.BeginUpdateHeader(HeaderFooterType.First);
                header.AppendText("{{forgotten}}");
                section.EndUpdateHeader(header);
                section.DifferentFirstPage = false;
                server.SaveDocument(template, DocumentFormat.OpenXml);
            }

            new WordDocumentService().MailMerge(template, output, """{"name":"Ada"}""");

            Assert.Contains("Dear Ada", new WordDocumentService().ReadAsMarkdown(output));
        }
        finally { File.Delete(template); File.Delete(output); }
    }

    [Fact]
    public void FindReplace_reaches_a_first_page_header_that_only_a_later_linked_section_shows()
    {
        var path = Path.Combine(Path.GetTempPath(), $"mcpoffice-linked-{Guid.NewGuid():N}.docx");
        try
        {
            using (var server = new RichEditDocumentServer())
            {
                var first = server.Document.Sections[0];
                var header = first.BeginUpdateHeader(HeaderFooterType.First);
                header.AppendText("old header");
                first.EndUpdateHeader(header);
                first.DifferentFirstPage = false;

                var second = server.Document.AppendSection();
                second.LinkHeaderToPrevious(HeaderFooterType.First);
                second.DifferentFirstPage = true;
                server.SaveDocument(path, DocumentFormat.OpenXml);
            }

            Assert.Equal(1, new WordDocumentService().FindReplace(path, "old", "new", useRegex: false, matchCase: false).Replacements);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void MailMerge_fills_a_header_in_an_odt()
    {
        var template = CreateTemplate(".odt", DocumentFormat.Odt);
        var output = Path.ChangeExtension(template, ".out.odt");
        try
        {
            new WordDocumentService().MailMerge(template, output, """{"name":"Ada","ref":"R-42","page":"1"}""");

            Assert.Equal("Ref R-42|Dear Ada|Page 1", ReadAll(output));
        }
        finally { File.Delete(template); File.Delete(output); }
    }

    private static void AddNote(NoteCollection notes, DocumentPosition position, string text)
    {
        var note = notes.Insert(position);
        var content = note.BeginUpdate();
        content.AppendText(text);
        note.EndUpdate(content);
    }

    private static string CreateTemplate() => CreateTemplate(".docx", DocumentFormat.OpenXml);

    private static string CreateTemplate(string extension, DocumentFormat format)
    {
        var path = Path.Combine(Path.GetTempPath(), $"mcpoffice-header-{Guid.NewGuid():N}{extension}");
        using var server = new RichEditDocumentServer();
        server.Document.AppendText("Dear {{name}}");
        var section = server.Document.Sections[0];
        var header = section.BeginUpdateHeader();
        header.AppendText("Ref {{ref}}");
        section.EndUpdateHeader(header);
        var footer = section.BeginUpdateFooter();
        footer.AppendText("Page {{page}}");
        section.EndUpdateFooter(footer);
        server.SaveDocument(path, format);
        return path;
    }

    private static string ReadAll(string path)
    {
        using var server = new RichEditDocumentServer();
        server.LoadDocument(path);
        var section = server.Document.Sections[0];
        var header = section.BeginUpdateHeader();
        var headerText = header.GetText(header.Range).Trim();
        section.EndUpdateHeader(header);
        var footer = section.BeginUpdateFooter();
        var footerText = footer.GetText(footer.Range).Trim();
        section.EndUpdateFooter(footer);
        return $"{headerText}|{server.Document.GetText(server.Document.Range).Trim()}|{footerText}";
    }
}
