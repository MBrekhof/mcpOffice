using DevExpress.Docs.Ocr;
using DevExpress.Drawing;
using McpOffice.Models;
using Microsoft.ML.OnnxRuntime;

namespace McpOffice.Services.Pdf;

/// <summary>One recognised word with the model's confidence (0..1, null when it gives none).</summary>
internal sealed record OcrWord(PdfWordBox Box, float? Confidence);

/// <summary>
/// <paramref name="Words"/> are upright and deskewed, ready for <see cref="LineGrouper"/>;
/// <paramref name="Prose"/> is the library's own block-by-block reading order.
/// </summary>
internal sealed record OcrPageText(IReadOnlyList<OcrWord> Words, string Prose);

/// <summary>
/// Runs the DevExpress docTR models on a page image. The models load on the first page anyone asks
/// for (~0.3 s) and stay for the life of the process.
/// </summary>
internal static class OcrReader
{
    // One page at a time: the server handles tool calls concurrently, and every recognition already
    // uses all cores and several hundred MB. The same lock guards the lazy load, so a failed load is
    // simply tried again on the next call.
    private static readonly Lock Gate = new();
    private static DocTrOcrProvider? _provider;

    public static OcrPageText Read(DXImage page)
    {
        IList<ImageTextFragment> fragments;
        lock (Gate)
        {
            fragments = new OcrEngine(_provider ??= Load()).RecognizeImage(page).TextFragments;
        }

        return Arrange(fragments, page.Width, page.Height);
    }

    private static DocTrOcrProvider Load()
    {
        // ONNX Runtime can send usage telemetry on Windows. These are lab documents: switch it off
        // before the first model is loaded.
        OrtEnv.Instance().DisableTelemetryEvents();
        return new DocTrOcrProvider(new DocTrOcrProviderOptions
        {
            DetectPageOrientation = true,
            MemoryAllocationMode = DocTrMemoryAllocationMode.OnDemand,
        });
    }

    private static OcrPageText Arrange(IList<ImageTextFragment> fragments, double pageWidth, double pageHeight)
    {
        var words = fragments
            .SelectMany(fragment => fragment.Lines
                .SelectMany(line => line.Words)
                .Select(w => new OcrWord(
                    OcrGeometry.Upright(
                        new PdfWordBox(w.Text, w.Bounds.X, w.Bounds.Y, w.Bounds.Width, w.Bounds.Height, null, null),
                        fragment.TextRotationAngle ?? 0, pageWidth, pageHeight),
                    w.Confidence)))
            .ToArray();

        var slope = OcrGeometry.EstimateSkew(words.Select(w => w.Box).ToArray());
        return new OcrPageText(
            words.Select(w => w with { Box = OcrGeometry.Deskew(w.Box, slope) }).ToArray(),
            string.Join(Environment.NewLine + Environment.NewLine, fragments.Select(f => f.Text)));
    }
}
