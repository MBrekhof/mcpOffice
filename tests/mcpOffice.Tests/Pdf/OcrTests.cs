using System.Drawing;
using DevExpress.Drawing;
using DevExpress.XtraRichEdit;
using DevExpress.XtraRichEdit.API.Native;
using McpOffice.Models;
using McpOffice.Services.Pdf;
using ModelContextProtocol;

namespace McpOffice.Tests.Pdf;

/// <summary>OCR takes every core, which starves the timing tests when both run at once.</summary>
[CollectionDefinition(nameof(OcrTests), DisableParallelization = true)]
public class OcrCollection;

[Collection(nameof(OcrTests))]
public class OcrTests
{
    private static readonly string[] Report =
    [
        "Analyserapport drinkwater",
        "Het onderzoek is uitgevoerd door het laboratorium in Glimmen",
        "Parameter\tResultaat\tEenheid",
        "Lood\t0,53\tmg/l",
        "Nitraat\t12,4\tmg/l",
        "Legionella\t100\tkve/l",
    ];

    [Fact]
    public void ReadText_reports_a_scan()
    {
        var scan = CreateScan(Report);
        try
        {
            var result = new PdfDocumentService().ReadText(scan, null, preserveLayout: false, maxChars: 200000);

            Assert.True(string.IsNullOrWhiteSpace(result.Pages[0].Text));
            Assert.Equal([1], result.ScannedPages);
        }
        finally { TestPdfDocuments.Delete(scan); }
    }

    [Fact]
    public void ReadText_does_not_report_blank_or_text_pages_as_scans()
    {
        var text = TestPdfDocuments.Create("Gewone tekst");
        var blank = TestPdfDocuments.Create();
        try
        {
            var service = new PdfDocumentService();
            Assert.Empty(service.ReadText(text, null, false, 200000).ScannedPages);
            Assert.Empty(service.ReadText(blank, null, false, 200000).ScannedPages);
        }
        finally { TestPdfDocuments.Delete(text, blank); }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1.5)]
    [InlineData(-1.5)]
    [InlineData(90)]
    [InlineData(180)]
    [InlineData(270)]
    public void OcrText_keeps_table_rows_together_however_the_page_was_scanned(double degrees)
    {
        var scan = CreateScan(Report, degrees);
        try
        {
            var page = Assert.Single(new PdfDocumentService().OcrText(scan, null, preserveLayout: true, maxPages: 5).Pages);
            // Without spaces: the model sometimes glues two words together, which is not what this tests.
            var lines = page.Text.Split('\n').Select(l => l.Replace(" ", "").Trim()).ToArray();

            Assert.Contains("Lood0,53mg/l", lines);
            Assert.Contains("Nitraat12,4mg/l", lines);
            Assert.InRange(Array.IndexOf(lines, "Analyserapportdrinkwater"), 0, Array.IndexOf(lines, "Lood0,53mg/l") - 1);
            Assert.InRange(page.MinConfidence!.Value, 0.0, 1.0);
        }
        finally { TestPdfDocuments.Delete(scan); }
    }

    // The value sits far to the right of its parameter: at 1.5 degrees the row drifts by about a line, so this fails without Deskew.
    [Theory]
    [InlineData(1.5)]
    [InlineData(-1.5)]
    public void OcrText_levels_a_skewed_wide_table(double degrees)
    {
        var tabs = new string('\t', 11);
        var scan = CreateScan(
        [
            "Het onderzoek is uitgevoerd door het laboratorium in Glimmen",
            "De monsters zijn genomen op het pompstation aan de noordzijde",
            "Alle resultaten gelden alleen voor de onderzochte monsters",
            $"Lood{tabs}0,53", $"Nitraat{tabs}12,4", $"Koper{tabs}7,81", $"Chloride{tabs}120", $"Sulfaat{tabs}36,9",
        ], degrees);
        try
        {
            var page = Assert.Single(new PdfDocumentService().OcrText(scan, null, preserveLayout: true, maxPages: 5).Pages);
            var lines = page.Text.Split('\n').Select(l => l.Replace(" ", "").Trim()).ToArray();

            Assert.Equal(["Lood0,53", "Nitraat12,4", "Koper7,81", "Chloride120", "Sulfaat36,9"], lines.Where(l => l.Length > 0).TakeLast(5));
        }
        finally { TestPdfDocuments.Delete(scan); }
    }

    [Fact]
    public void ReadText_reports_a_scan_that_carries_a_stamped_footer()
    {
        var scan = CreateScan(Report, footer: "Pagina 1 van 4");
        try
        {
            var result = new PdfDocumentService().ReadText(scan, "1", preserveLayout: false, maxChars: 200000);

            Assert.Contains("Pagina 1 van", result.Pages[0].Text);
            Assert.Equal([1], result.ScannedPages);
        }
        finally { TestPdfDocuments.Delete(scan); }
    }

    [Fact]
    public void OcrText_without_layout_returns_unpadded_text()
    {
        var scan = CreateScan(Report);
        try
        {
            var service = new PdfDocumentService();
            var prose = service.OcrText(scan, null, preserveLayout: false, maxPages: 5).Pages[0].Text;

            Assert.Contains("Analyserapport", prose);
            Assert.DoesNotContain("   ", prose);
        }
        finally { TestPdfDocuments.Delete(scan); }
    }

    [Fact]
    public void OcrText_stops_at_maxPages_and_says_so()
    {
        var pdf = TestPdfDocuments.CreateMultiPage(3);
        try
        {
            var service = new PdfDocumentService();

            var capped = service.OcrText(pdf, "2-3", preserveLayout: true, maxPages: 1);
            Assert.True(capped.Truncated);
            Assert.Equal(3, capped.PageCount);
            Assert.Equal(2, Assert.Single(capped.Pages).PageNumber);
            Assert.Contains("marker2", capped.Pages[0].Text.Replace(" ", ""));

            Assert.False(service.OcrText(pdf, "3", preserveLayout: true, maxPages: 1).Truncated);
        }
        finally { TestPdfDocuments.Delete(pdf); }
    }

    [Fact]
    public void OcrText_of_a_blank_page_is_empty_not_an_error()
    {
        var blank = TestPdfDocuments.Create();
        try
        {
            var page = Assert.Single(new PdfDocumentService().OcrText(blank, null, preserveLayout: true, maxPages: 5).Pages);
            Assert.Equal(string.Empty, page.Text);
            Assert.Null(page.MinConfidence);
            Assert.Empty(page.LowConfidenceWords);
        }
        finally { TestPdfDocuments.Delete(blank); }
    }

    [Fact]
    public void OcrText_validates_its_input()
    {
        var pdf = TestPdfDocuments.Create("x");
        try
        {
            var service = new PdfDocumentService();
            Assert.StartsWith("[range_too_large]", Assert.Throws<McpException>(() => service.OcrText(pdf, null, preserveLayout: true, maxPages: 0)).Message);
            Assert.StartsWith("[page_not_found]", Assert.Throws<McpException>(() => service.OcrText(pdf, "2", preserveLayout: true, maxPages: 5)).Message);
            Assert.StartsWith("[file_not_found]", Assert.Throws<McpException>(() => service.OcrText(@"C:\nope\scan.pdf", null, preserveLayout: true, maxPages: 5)).Message);
        }
        finally { TestPdfDocuments.Delete(pdf); }
    }

    [Fact]
    public async Task OcrText_handles_concurrent_calls()
    {
        var scan = CreateScan(Report);
        try
        {
            var texts = await Task.WhenAll(Enumerable.Range(0, 4)
                .Select(_ => Task.Run(() => new PdfDocumentService().OcrText(scan, null, preserveLayout: true, maxPages: 5).Pages[0].Text)));

            Assert.All(texts, text => Assert.Equal(texts[0], text));
            Assert.Contains("Nitraat", texts[0]);
        }
        finally { TestPdfDocuments.Delete(scan); }
    }

    // An image of 200 x 100. The word sits at the top left once upright: 10 from the left, 5 from the top, 40 wide, 12 high.
    [Theory]
    [InlineData(0, 10, 5, 40, 12, 200, 100)]
    [InlineData(180, 150, 83, 40, 12, 200, 100)]
    [InlineData(90, 183, 10, 12, 40, 200, 100)]
    [InlineData(270, 5, 50, 12, 40, 200, 100)]
    public void Upright_maps_a_turned_box_back(double angle, double x, double y, double w, double h, double imageW, double imageH)
    {
        var box = OcrGeometry.Upright(Box("w", x, y, w, h), angle, imageW, imageH);

        Assert.Equal((10, 5, 40, 12), (box.X, box.Y, box.Width, box.Height));
    }

    // Columns up to 700 apart, rows 24 apart, boxes off by up to 2: one row of drift is a slope of 0.034, the easy one to get wrong.
    [Theory]
    [InlineData(0, 5, new[] { 0, 700 })]
    [InlineData(0, 25, new[] { 0, 700 })]
    [InlineData(0.026, 5, new[] { 0, 700 })]
    [InlineData(0.026, 25, new[] { 0, 400, 700 })]
    [InlineData(-0.026, 25, new[] { 0, 400, 700 })]
    [InlineData(0.06, 25, new[] { 0, 400, 700 })]
    public void EstimateSkew_measures_a_wide_table_without_any_prose(double slope, int rows, int[] columns)
    {
        var random = new Random(1);
        var words = Enumerable.Range(0, rows).SelectMany(row => columns.Select(x =>
            Box("w", x, (row * 24) + (slope * x) + (random.NextDouble() * 4) - 2, 60, 18))).ToArray();

        Assert.InRange(OcrGeometry.EstimateSkew(words), slope - 0.004, slope + 0.004);
    }

    [Fact]
    public void EstimateSkew_is_not_fooled_by_evenly_spaced_columns()
    {
        // One row of drift between neighbouring columns is a slope of 0.060, so -0.025 fits almost as well as the real 0.035.
        var words = Enumerable.Range(0, 45).SelectMany(row => new[] { 90, 440, 790 }.Select(x =>
            Box("w", x, 93 + (21 * row) + (0.035 * (x + 30)), 60, 14))).ToArray();

        Assert.InRange(OcrGeometry.EstimateSkew(words), 0.031, 0.039);
    }

    [Fact]
    public void EstimateSkew_leaves_a_level_page_with_panels_half_a_row_apart_alone()
    {
        var words = Enumerable.Range(0, 20).SelectMany(row => new[] { Box("a", 90, 200 + (24 * row), 60, 16), Box("b", 240, 200 + (24 * row), 60, 16), Box("c", 640, 212 + (24 * row), 60, 16), Box("d", 790, 212 + (24 * row), 60, 16) })
            .Concat(Enumerable.Range(0, 8).SelectMany(row => new[] { 90, 690, 870 }.Select(x => Box("e", x, 850 + (24 * row), 60, 16))))
            .ToArray();

        Assert.InRange(OcrGeometry.EstimateSkew(words), -0.004, 0.004);
    }

    [Fact]
    public void EstimateSkew_samples_a_very_dense_page()
    {
        var words = Enumerable.Range(0, 200).SelectMany(row => Enumerable.Range(0, 40).Select(column =>
            Box("w", (column * 90) + (row * 37 % 60), (row * 24) + (0.026 * ((column * 90) + (row * 37 % 60) + 30)), 60, 18))).ToArray();
        var watch = System.Diagnostics.Stopwatch.StartNew();

        Assert.InRange(OcrGeometry.EstimateSkew(words), 0.022, 0.030);
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(5), $"{watch.Elapsed}");
    }

    [Fact]
    public void EstimateSkew_leaves_a_page_with_little_text_alone()
    {
        Assert.Equal(0, OcrGeometry.EstimateSkew([]));
        Assert.Equal(0, OcrGeometry.EstimateSkew([Box("a", 0, 0, 10, 10)]));
        // Two level lines of three short words with a few pixels of jitter.
        Assert.InRange(OcrGeometry.EstimateSkew(
            [Box("a", 0, 0, 20, 18), Box("b", 30, 2, 20, 18), Box("c", 60, 1, 20, 18), Box("d", 0, 40, 20, 18), Box("e", 30, 39, 20, 18), Box("f", 60, 41, 20, 18)]), -0.03, 0.03);
    }

    private static PdfWordBox Box(string text, double x, double y, double w, double h) => new(text, x, y, w, h, null, null);

    /// <summary>A PDF whose only content is a picture of the given text, turned clockwise by <paramref name="degrees"/>.</summary>
    private static string CreateScan(string[] paragraphs, double degrees = 0, string? footer = null)
    {
        var source = TestPdfDocuments.Create(paragraphs);
        var scan = Path.Combine(Path.GetTempPath(), $"mcpoffice-scan-{Guid.NewGuid():N}.pdf");
        var png = Path.ChangeExtension(scan, ".png");
        try
        {
            new PdfDocumentService().RenderPage(source, 1, png, dpi: 150, format: null, overwrite: true);

            using var pngStream = new MemoryStream(File.ReadAllBytes(png));
            using var page = DXImage.FromStream(pngStream);
            var sideways = degrees is 90 or 270;
            using var turned = new DXBitmap(sideways ? page.Height : page.Width, sideways ? page.Width : page.Height);
            using (var graphics = DXGraphics.FromImage(turned))
            {
                graphics.Clear(Color.White);
                graphics.TranslateTransform(turned.Width / 2f, turned.Height / 2f);
                graphics.RotateTransform((float)degrees);
                graphics.DrawImage(page, new RectangleF(-page.Width / 2f, -page.Height / 2f, page.Width, page.Height));
            }

            using var server = new RichEditDocumentServer();
            var section = server.Document.Sections[0];
            section.Margins.Left = section.Margins.Right = section.Margins.Top = section.Margins.Bottom = 0;
            using var turnedPng = new MemoryStream();
            turned.Save(turnedPng, DXImageFormat.Png);
            turnedPng.Position = 0;
            var picture = server.Document.Images.Append(DocumentImageSource.FromStream(turnedPng));
            picture.ScaleX = picture.ScaleY = Math.Min(section.Page.Width / picture.Size.Width, section.Page.Height / picture.Size.Height) * 0.9f;
            if (footer is not null)
            {
                server.Document.AppendText(footer);
            }

            server.ExportToPdf(scan);
            return scan;
        }
        finally { TestPdfDocuments.Delete(source, png); }
    }
}
