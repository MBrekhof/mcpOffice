using McpOffice.Models;

namespace McpOffice.Services.Pdf;

/// <summary>
/// Puts OCR word boxes into the frame <see cref="LineGrouper"/> expects: upright, level lines, Y
/// growing downward. A scan is often fed in sideways or a degree off, and the OCR library reports
/// boxes relative to the image as it was scanned.
/// </summary>
public static class OcrGeometry
{
    // Slopes tried, in thousandths: up to about 6 degrees either way.
    private const int MaxSlopePermille = 100;
    // Most pages are level. A page is only moved when level fits clearly worse than the best slope...
    private const double LevelTie = 0.97;
    private const double Level = 0.004;
    // ...and when the opposite slope does not fit about as well: two panels side by side, half a row
    // apart, look equally skewed both ways.
    private const double MirrorTie = 0.9;
    // Pairs grow with the square of the words; a random sample of a dense page says the same.
    private const int MaxWords = 800;

    /// <summary>
    /// Maps a box from an image whose text is turned <paramref name="clockwiseAngle"/> degrees
    /// (0, 90, 180 or 270) to the frame in which that text is upright.
    /// </summary>
    public static PdfWordBox Upright(PdfWordBox box, double clockwiseAngle, double imageWidth, double imageHeight)
        => ((((int)Math.Round(clockwiseAngle / 90) % 4) + 4) % 4) switch
        {
            1 => box with { X = box.Y, Y = imageWidth - box.X - box.Width, Width = box.Height, Height = box.Width },
            2 => box with { X = imageWidth - box.X - box.Width, Y = imageHeight - box.Y - box.Height },
            3 => box with { X = imageHeight - box.Y - box.Height, Y = box.X, Width = box.Height, Height = box.Width },
            _ => box,
        };

    /// <summary>
    /// Vertical drift per unit of X: the slope at which the most pairs of words sit on one line. Works
    /// from word positions alone, because the OCR library's own lines break a table row at every column
    /// and sometimes mix two rows. A slope that is off by exactly one table row still pairs all rows but
    /// one; a sentence or a fourth column settles it. A skewed page that holds nothing but a regular table
    /// of two or three columns and more than about 10 rows can still end up a row off.
    /// </summary>
    public static double EstimateSkew(IReadOnlyList<PdfWordBox> words)
    {
        if (words.Count < 2)
        {
            return 0;
        }

        if (words.Count > MaxWords)
        {
            var sample = words.ToArray();
            new Random(0).Shuffle(sample);
            words = sample[..MaxWords];
        }

        var tolerance = words.Select(w => w.Height).Order().ElementAt(words.Count / 2) / 2;
        var pairs = new List<(double Dx, double Dy)>();
        var centres = words.Select(w => (X: CentreX(w), Y: CentreY(w))).ToArray();
        for (var i = 0; i < centres.Length; i++)
        {
            for (var j = i + 1; j < centres.Length; j++)
            {
                var dx = centres[j].X - centres[i].X;
                var dy = centres[j].Y - centres[i].Y;
                if (Math.Abs(dy) < (Math.Abs(dx) * MaxSlopePermille / 1000) + tolerance)
                {
                    pairs.Add((dx, dy));
                }
            }
        }

        // Plain loop: a dense page has 100,000 pairs, tried at 201 slopes.
        double Fit(double slope)
        {
            var fit = 0.0;
            foreach (var (dx, dy) in pairs)
            {
                var miss = Math.Abs(dy - (slope * dx));
                if (miss < tolerance)
                {
                    fit += tolerance - miss;
                }
            }

            return fit;
        }

        var fits = Enumerable.Range(-MaxSlopePermille, (2 * MaxSlopePermille) + 1)
            .Select(s => (Slope: s / 1000.0, Fit: Fit(s / 1000.0)))
            .ToArray();
        var best = fits.MaxBy(f => f.Fit);
        var level = fits.Where(f => Math.Abs(f.Slope) <= Level).MaxBy(f => f.Fit);
        if (level.Fit >= best.Fit * LevelTie)
        {
            return level.Slope;
        }

        return Fit(-best.Slope) >= best.Fit * MirrorTie ? 0 : best.Slope;
    }

    public static PdfWordBox Deskew(PdfWordBox box, double slope) => box with { Y = box.Y - (slope * CentreX(box)) };

    private static double CentreX(PdfWordBox box) => box.X + (box.Width / 2);

    private static double CentreY(PdfWordBox box) => box.Y + (box.Height / 2);
}
