using System.ComponentModel;
using McpOffice.Services.Word;
using ModelContextProtocol.Server;

namespace McpOffice.Tools;

[McpServerToolType]
public static class WordTools
{
    private static readonly IWordDocumentService Service = new WordDocumentService();

    [McpServerTool(Name = "word_get_outline")]
    [Description("Returns the heading tree of a .docx or .odt file as [{level,text}]. Cheap: call it first on a long document, then read one section with the heading parameter of word_read_markdown or word_read_structured.")]
    public static object WordGetOutline(
        [Description("Absolute path to the .docx or .odt file")] string path)
        => Service.GetOutline(path);

    [McpServerTool(Name = "word_get_metadata")]
    [Description("Returns core .docx metadata, page count, and word count.")]
    public static object WordGetMetadata(
        [Description("Absolute path to the .docx or .odt file")] string path)
        => Service.GetMetadata(path);

    [McpServerTool(Name = "word_read_markdown")]
    [Description("Returns a Markdown projection of a .docx or .odt file. Preserves headings and paragraph text. Word-exported .odt is read for content, not styling: headings, paragraphs and table text come through, automatic heading numbers do not. A long document comes in parts: when the text ends with a [truncated: ...] line, continue with the offset it names and the same heading, if one was given.")]
    public static string WordReadMarkdown(
        [Description("Absolute path to the .docx or .odt file")] string path,
        [Description("Read only the section under this heading, subsections included: its text as word_get_outline returns it. When the same text occurs more than once, put the parent heading in front: 'Part 2 > Results'.")] string? heading = null,
        [Description("Character to start from, within the section when heading is given. Take it from the [truncated: ...] line.")] int offset = 0,
        [Description("Maximum characters to return. The default fits in one tool result.")] int maxChars = WordReadScope.DefaultMaxChars)
        => Service.ReadAsMarkdown(path, heading, offset, maxChars);

    [McpServerTool(Name = "word_read_structured")]
    [Description("Returns a structured tree of blocks (headings, paragraphs with runs), tables, images, and document properties. Use for surgical edits or when run-level formatting matters. A long document comes in parts: when truncated=true, continue with offset=nextOffset and the same heading, if one was given. Blocks and tables count together as items, in document order; totalItems is how many there are.")]
    public static object WordReadStructured(
        [Description("Absolute path to the .docx or .odt file")] string path,
        [Description("Read only the section under this heading, subsections included: its text as word_get_outline returns it. When the same text occurs more than once, put the parent heading in front: 'Part 2 > Results'.")] string? heading = null,
        [Description("Item to start from, within the section when heading is given: nextOffset of the previous result.")] int offset = 0,
        [Description("Maximum characters of JSON for the blocks and tables. The default fits in one tool result.")] int maxChars = WordReadScope.DefaultMaxChars)
        => Service.ReadStructured(path, heading, offset, maxChars);

    [McpServerTool(Name = "word_list_comments")]
    [Description("Returns all comments in a .docx file: id, author, date, comment body text, and the anchored text it relates to.")]
    public static object WordListComments(
        [Description("Absolute path to the .docx or .odt file")] string path)
        => Service.ListComments(path);

    [McpServerTool(Name = "word_list_revisions")]
    [Description("Returns all tracked-change revisions: type (insert/delete/format/...), author, date, and affected text.")]
    public static object WordListRevisions(
        [Description("Absolute path to the .docx or .odt file")] string path)
        => Service.ListRevisions(path);

    [McpServerTool(Name = "word_create_blank")]
    [Description("Creates an empty .docx file at the given absolute path. Throws file_exists unless overwrite=true.")]
    public static string WordCreateBlank(
        [Description("Absolute path where the .docx will be written")] string path,
        [Description("If true, replace an existing file at the path")] bool overwrite = false)
        => Service.CreateBlank(path, overwrite);

    [McpServerTool(Name = "word_create_from_markdown")]
    [Description("Creates a .docx file from Markdown source. Supports headings, bold/italic, lists, and tables. Optionally styles the document from a .dotx/.docx template. Throws file_exists unless overwrite=true.")]
    public static string WordCreateFromMarkdown(
        [Description("Absolute path where the .docx will be written")] string path,
        [Description("Markdown source")] string markdown,
        [Description("If true, replace an existing file at the path")] bool overwrite = false,
        [Description("Optional absolute path to a .dotx/.docx template whose styles (Heading 1-6, Normal, tables, headers/footers) the document is built on")] string? templatePath = null)
        => Service.CreateFromMarkdown(path, markdown, overwrite, templatePath);

    [McpServerTool(Name = "word_append_markdown")]
    [Description("Appends Markdown content to an existing .docx file. Same Markdown subset as word_create_from_markdown.")]
    public static string WordAppendMarkdown(
        [Description("Absolute path to the .docx or .odt file")] string path,
        [Description("Markdown source to append")] string markdown)
        => Service.AppendMarkdown(path, markdown);

    [McpServerTool(Name = "word_find_replace")]
    [Description("Finds and replaces text in a .docx file, headers, footers, foot- and endnotes and text boxes included (text boxes not in .odt). Returns { Replacements: int }.")]
    public static object WordFindReplace(
        [Description("Absolute path to the .docx or .odt file")] string path,
        [Description("Text or regex pattern to find")] string find,
        [Description("Replacement text")] string replace,
        [Description("If true, treat 'find' as a .NET regular expression")] bool useRegex = false,
        [Description("If true, match case")] bool matchCase = false)
        => Service.FindReplace(path, find, replace, useRegex, matchCase);

    [McpServerTool(Name = "word_insert_paragraph")]
    [Description("Inserts a paragraph at the given paragraph index (0-based, must be in [0, paragraphCount]). Optional style by name (e.g. 'Heading 1').")]
    public static string WordInsertParagraph(
        [Description("Absolute path to the .docx or .odt file")] string path,
        [Description("0-based paragraph index. Use paragraphCount to append at the end.")] int atIndex,
        [Description("Paragraph text")] string text,
        [Description("Optional paragraph style name (e.g. 'Heading 1', 'Normal'). Null = default style.")] string? style = null)
        => Service.InsertParagraph(path, atIndex, text, style);

    [McpServerTool(Name = "word_insert_table")]
    [Description("Inserts a table at the given paragraph index. headers becomes the first row; each entry in rows becomes a body row. Cell counts beyond headers.Length are truncated.")]
    public static string WordInsertTable(
        [Description("Absolute path to the .docx or .odt file")] string path,
        [Description("0-based paragraph index where the table is inserted")] int atIndex,
        [Description("Header row cell texts")] string[] headers,
        [Description("Body rows (array of arrays of cell texts)")] string[][] rows)
        => Service.InsertTable(path, atIndex, headers, rows.Select(r => (IReadOnlyList<string>)r).ToList());

    [McpServerTool(Name = "word_set_metadata")]
    [Description("Sets core document properties. Supported keys: author, title, subject, keywords. Unknown keys throw unsupported_format.")]
    public static string WordSetMetadata(
        [Description("Absolute path to the .docx or .odt file")] string path,
        [Description("Map of property name to value. Allowed keys: author, title, subject, keywords.")] Dictionary<string, string> properties)
        => Service.SetMetadata(path, properties);

    [McpServerTool(Name = "word_mail_merge")]
    [Description("Replaces {{token}} placeholders in templatePath with values from dataJson and writes to outputPath, headers, footers, foot- and endnotes and text boxes included (text boxes not in .odt). Throws merge_field_missing if any token has no value, file_exists if outputPath already exists unless overwrite=true.")]
    public static string WordMailMerge(
        [Description("Absolute path to the .docx or .odt template containing {{token}} placeholders")] string templatePath,
        [Description("Absolute path where the merged .docx will be written")] string outputPath,
        [Description("JSON object mapping token name to value")] string dataJson,
        [Description("If true, replace an existing file at outputPath")] bool overwrite = false)
        => Service.MailMerge(templatePath, outputPath, dataJson, overwrite);

    [McpServerTool(Name = "word_convert")]
    [Description("Converts a .docx, .odt or Markdown (.md/.markdown) file to pdf, html, rtf, txt, markdown, docx, or odt. A Markdown input is rendered by the same engine as word_create_from_markdown, so an existing .md becomes a PDF or .docx in one call without its content passing through the context; relative image paths resolve against the .md file's directory. Format is inferred from outputPath when omitted. Throws file_exists if outputPath already exists unless overwrite=true.")]
    public static string WordConvert(
        [Description("Absolute path to the input .docx, .odt, .md or .markdown file")] string inputPath,
        [Description("Absolute path where the converted file will be written")] string outputPath,
        [Description("Optional output format: pdf, html, rtf, txt, markdown, md, docx, or odt. Inferred from outputPath extension when null.")] string? format = null,
        [Description("If true, replace an existing file at outputPath")] bool overwrite = false)
        => Service.Convert(inputPath, outputPath, format, overwrite);
}
