using DevExpress.Spreadsheet;
using McpOffice.Models;
using McpOffice.Services.Excel;
using ModelContextProtocol;

namespace McpOffice.Tests.Excel;

public class FindTests
{
    [Theory]
    [InlineData("lood", "Data!A2 Hidden!C3")]
    [InlineData("0.53", "Data!B2")]              // stored value
    [InlineData("12.50%", "Data!B3")]            // what the cell displays; stored as 0.125
    [InlineData("2026-12-26", "Data!C2")]        // a date by its ISO form
    [InlineData("26/12/2026", "Data!C2")]        // the same date as displayed
    [InlineData("SUM(", "Data!B4")]
    [InlineData("#DIV/0!", "Data!B5")]
    [InlineData("absent", "")]
    public void Find_matches_value_display_text_and_formula(string query, string expected)
        => WithWorkbook(path => Assert.Equal(expected, Addresses(Find(path, query))));

    [Fact]
    public void Find_returns_value_and_formula_of_the_hit()
        => WithWorkbook(path =>
        {
            var hit = Assert.Single(Find(path, "SUM(").Matches);
            Assert.Equal("=SUM(B2:B3)", hit.Formula);
            Assert.Equal(0.655, Assert.IsType<double>(hit.Value), 6);
        });

    [Fact]
    public void Find_options_narrow_the_search()
        => WithWorkbook(path =>
        {
            Assert.Equal("Hidden!C3", Addresses(Find(path, "lood", sheetName: "Hidden")));
            Assert.Equal("Hidden!C3", Addresses(Find(path, "lood", matchCase: true)));
            Assert.Equal("Data!A2", Addresses(Find(path, "lood", wholeCell: true)));
            Assert.Equal("Data!C2", Addresses(Find(path, "2026-12-26", wholeCell: true)));
            Assert.Empty(Find(path, "00:00").Matches);
            Assert.Empty(Find(path, "SUM(", includeFormulas: false).Matches);
        });

    [Fact]
    public void Find_caps_the_matches_but_counts_them_all()
        => WithWorkbook(path =>
        {
            var result = Find(path, "lood", maxResults: 1);
            Assert.Equal("Data!A2", Addresses(result));
            Assert.Equal(2, result.TotalMatches);
            Assert.True(result.Truncated);
            Assert.False(Find(path, "lood", maxResults: 2).Truncated);
        });

    [Fact]
    public void Find_cuts_long_texts_and_formulas()
    {
        var path = TestExcelWorkbooks.Create(w =>
        {
            w.Worksheets[0].Cells["A1"].Value = "needle" + new string('x', 2000);
            w.Worksheets[0].Cells["A2"].Formula = "=LEN(\"needle\"&\"" + new string('x', 250) + "\")";
        });
        try
        {
            var matches = Find(path, "needle").Matches;
            Assert.Equal(201, Assert.IsType<string>(matches[0].Value).Length);
            Assert.Equal(201, matches[1].Formula!.Length);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void Find_matches_array_formulas_and_custom_text_formats()
    {
        var path = TestExcelWorkbooks.Create(w =>
        {
            var sheet = w.Worksheets[0];
            sheet.Name = "Data";
            sheet.Cells["A1"].Value = 1;
            sheet.Cells["A2"].Value = 2;
            sheet.Range["B1:B2"].ArrayFormula = "=A1:A2*21";
            sheet.Cells["C1"].Value = "42";
            sheet.Cells["C1"].NumberFormat = "General;General;General;\"ID: \"@";
            w.CalculateFull();
        });
        try
        {
            Assert.Equal("Data!B1 Data!B2", Addresses(Find(path, "A1:A2")));
            Assert.Equal("Data!C1", Addresses(Find(path, "ID: 42")));
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void Find_validates_its_input()
        => WithWorkbook(path =>
        {
            Assert.StartsWith("[invalid_operation]", Assert.Throws<McpException>(() => Find(path, "")).Message);
            Assert.StartsWith("[range_too_large]", Assert.Throws<McpException>(() => Find(path, "x", maxResults: 0)).Message);
            Assert.StartsWith("[sheet_not_found]", Assert.Throws<McpException>(() => Find(path, "x", sheetName: "nope")).Message);
        });

    private static ExcelFindResult Find(string path, string query, string? sheetName = null, bool includeFormulas = true,
        bool matchCase = false, bool wholeCell = false, int maxResults = 100)
        => new ExcelWorkbookService().Find(path, query, sheetName, includeFormulas, matchCase, wholeCell, maxResults);

    private static string Addresses(ExcelFindResult result) => string.Join(' ', result.Matches.Select(m => $"{m.Sheet}!{m.Address}"));

    private static void WithWorkbook(Action<string> test)
    {
        var path = TestExcelWorkbooks.Create(workbook =>
        {
            var data = workbook.Worksheets[0];
            data.Name = "Data";
            data.Cells["A2"].Value = "Lood";
            data.Cells["B2"].Value = 0.53;
            data.Cells["B3"].Value = 0.125;
            data.Cells["B3"].NumberFormat = "0.00%";
            data.Cells["C2"].Value = new DateTime(2026, 12, 26);
            data.Cells["C2"].NumberFormat = "dd\\/mm\\/yyyy";
            data.Cells["B4"].Formula = "=SUM(B2:B3)";
            data.Cells["B5"].Formula = "=1/0";

            var hidden = workbook.Worksheets.Add("Hidden");
            hidden.Cells["C3"].Value = "loodgehalte";
            hidden.Visible = false;
            workbook.CalculateFull();
        });
        try { test(path); }
        finally { File.Delete(path); }
    }
}
