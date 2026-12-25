using McpOffice.Services.Excel;

namespace McpOffice.Tests.Excel;

/// <summary>
/// Gated regression test against RingOnderzoek.xlsm. DevExpress 25.2/26.1 loaded this file with an
/// inconsistent WorksheetCollection (Count 1, foreach 0, [0] threw), so every tool reported an empty
/// workbook. Fixed upstream in 26.2.3; this fails if it ever comes back.
///
/// Gated on the sample file being present (passes silently on machines where it is absent).
/// </summary>
public class RingOnderzoekStructureTests
{
    private const string SamplePath = @"C:\Projects\mcpOffice-samples\RingOnderzoek.xlsm";

    [Fact]
    public void GetStructure_returns_both_sheets()
    {
        if (!File.Exists(SamplePath)) return;

        var s = new ExcelWorkbookService().GetStructure(SamplePath, includeSheets: true, includeFormulaCounts: true, includeDefinedNames: true);

        Assert.Equal(2, s.SheetCount);
        Assert.Equal(["Vertaaltabel", "Afrondingstabel"], s.Sheets!.Select(x => x.Name));
        Assert.Equal(s.DefinedNames!.Count, s.DefinedNameCount);
    }

    [Fact]
    public void ReadSheet_by_index_returns_cells()
    {
        if (!File.Exists(SamplePath)) return;

        var sheet = new ExcelWorkbookService().ReadSheet(SamplePath, sheetName: null, sheetIndex: 0, range: "B2:C3", includeFormulas: false, includeFormats: false, maxCells: 100);

        Assert.Equal("Vertaaltabel", sheet.Sheet);
        Assert.NotEmpty(sheet.Cells);
    }
}
