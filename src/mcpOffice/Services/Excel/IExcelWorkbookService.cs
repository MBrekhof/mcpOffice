using McpOffice.Models;

namespace McpOffice.Services.Excel;

public interface IExcelWorkbookService
{
    IReadOnlyList<ExcelSheetInfo> ListSheets(string path);
    ExcelSheetData ReadSheet(
        string path,
        string? sheetName,
        int? sheetIndex,
        string? range,
        bool includeFormulas,
        bool includeFormats,
        int maxCells);
    ExcelVbaProject ExtractVba(string path);
    ExcelWorkbookMetadata GetMetadata(string path);
    IReadOnlyList<ExcelDefinedName> ListDefinedNames(string path);
    IReadOnlyList<ExcelFormulaCell> ListFormulas(
        string path,
        string? sheetName,
        bool includeValues,
        int maxFormulas);
    ExcelFindResult Find(
        string path,
        string query,
        string? sheetName,
        bool includeFormulas,
        bool matchCase,
        bool wholeCell,
        int maxResults);
    ExcelWorkbookStructure GetStructure(
        string path,
        bool includeSheets,
        bool includeFormulaCounts,
        bool includeDefinedNames);
    ExcelVbaAnalysis AnalyzeVba(
        string path,
        bool includeProcedures,
        bool includeCallGraph,
        bool includeReferences,
        string? moduleName = null);
    string RenderVbaCallgraph(
        string path,
        string format,
        string? moduleName,
        string? procedureName,
        int depth,
        string direction,
        string layout,
        int maxNodes);
    ConversionHints SuggestVbaConversion(
        string path,
        string? moduleName,
        string? targetParadigm);
    ExcelVbaEntryPointsResult ListVbaEntryPoints(
        string path,
        bool includeUnreachable,
        string? moduleName);
    ExcelVbaSheetAccessResult MapVbaSheetAccess(
        string path,
        string? moduleName,
        string? sheetName,
        bool includeUnresolved,
        bool includeRecords = true,
        int maxRecords = 100);
    ExcelVbaFormControlsResult ListVbaFormControls(string path, string? formName);
    ExcelVbaCorpusResult CompareVbaCorpus(
        IReadOnlyList<string>? paths,
        string? directory,
        int minOccurrences,
        int maxProcedures,
        bool includeNearDuplicates);
    ExcelExportCsvResult ExportCsv(
        string path,
        string outputPath,
        string? sheetName,
        int? sheetIndex,
        string? range,
        bool overwrite,
        int maxRows,
        bool trimTrailingEmptyRows = false);
    ExcelWriteResult CreateWorkbook(
        string path,
        IReadOnlyList<ExcelSheetSpec> sheets,
        IReadOnlyList<ExcelOperation>? operations,
        bool overwrite);
    ExcelWriteResult UpdateWorkbook(
        string inputPath,
        string outputPath,
        IReadOnlyList<ExcelOperation> operations,
        bool overwrite);
}
