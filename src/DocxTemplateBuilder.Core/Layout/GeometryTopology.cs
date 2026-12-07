using DocxTemplateBuilder.Core.Model;

namespace DocxTemplateBuilder.Core.Layout;

public enum GeometryRole
{
    None,
    Separator,
    Frame,
    Grid
}

public sealed class GeometryAnalysis
{
    public GeometryRole Role { get; set; }
    public double Confidence { get; set; }
    public List<int> XAnchors { get; set; } = new();
    public List<int> YAnchors { get; set; } = new();
    public List<string> Evidence { get; set; } = new();
    public List<string> DecorationObjects { get; set; } = new();
}

public sealed class GeometryTopologyAnalyzer
{
    private const int Tolerance = 90;

    public GeometryAnalysis Analyze(SectionSpec section)
    {
        var lines = section.Objects.Where(IsLine).ToList();
        var boxes = section.Objects.Where(IsBox).ToList();
        var content = section.Objects.Where(IsContent).ToList();

        var result = new GeometryAnalysis();
        result.DecorationObjects.AddRange(lines.Concat(boxes).Select(x => x.Name));

        if (lines.Count == 0 && boxes.Count == 0)
            return result;

        var hLines = lines.Where(IsHorizontal).ToList();
        var vLines = lines.Where(IsVertical).ToList();

        // A lone horizontal/vertical rule is a separator, not a table.
        if (boxes.Count == 0 && (hLines.Count + vLines.Count) <= 2)
        {
            result.Role = GeometryRole.Separator;
            result.Confidence = 0.90;
            result.Evidence.Add("one-or-two-isolated-lines");
            return result;
        }

        // A frame without internal partitions is a framed block.
        if (boxes.Count > 0 && vLines.Count == 0 && hLines.Count == 0)
        {
            result.Role = GeometryRole.Frame;
            result.Confidence = 0.90;
            result.Evidence.Add("box-without-internal-partitions");
            AddBoxAnchors(boxes, result);
            return result;
        }

        // Build candidate grid anchors from box edges + actual lines.
        var xs = new List<int>();
        var ys = new List<int>();
        foreach (var b in boxes)
        {
            xs.Add(b.Bounds.Left);
            xs.Add(b.Bounds.Left + b.Bounds.Width);
            ys.Add(b.Bounds.Top);
            ys.Add(b.Bounds.Top + b.Bounds.Height);
        }
        foreach (var l in vLines) xs.Add(l.Bounds.Left);
        foreach (var l in hLines) ys.Add(l.Bounds.Top);

        result.XAnchors = Cluster(xs);
        result.YAnchors = Cluster(ys);

        // Grid requires BOTH dimensions and content distributed into multiple cells.
        var hasColumns = result.XAnchors.Count >= 3; // >= 2 columns
        var hasRows = result.YAnchors.Count >= 2;    // header/detail may live in adjacent Crystal sections
        var partitionCount = vLines.Count + hLines.Count;
        var occupiedColumns = CountOccupiedBands(content, result.XAnchors, horizontal: true);

        if (hasColumns && hasRows && partitionCount >= 2 && occupiedColumns >= 2)
        {
            result.Role = GeometryRole.Grid;
            result.Confidence = Math.Min(0.98, 0.70 + 0.04 * partitionCount + 0.03 * occupiedColumns);
            result.Evidence.Add($"connected-grid-candidate:v={vLines.Count},h={hLines.Count},boxes={boxes.Count}");
            result.Evidence.Add($"occupied-columns={occupiedColumns}");
            return result;
        }

        // Several parallel rules often describe signature lines/bands.
        if (boxes.Count == 0 && (hLines.Count > 0 || vLines.Count > 0))
        {
            result.Role = GeometryRole.Separator;
            result.Confidence = 0.80;
            result.Evidence.Add("parallel-or-disconnected-rules");
            return result;
        }

        result.Role = boxes.Count > 0 ? GeometryRole.Frame : GeometryRole.Separator;
        result.Confidence = 0.60;
        result.Evidence.Add("geometry-present-but-no-closed-grid-topology");
        return result;
    }

    private static int CountOccupiedBands(List<ReportObjectSpec> content, List<int> anchors, bool horizontal)
    {
        if (anchors.Count < 2) return 0;
        var occupied = new HashSet<int>();
        foreach (var obj in content)
        {
            var center = horizontal
                ? obj.Bounds.Left + obj.Bounds.Width / 2
                : obj.Bounds.Top + obj.Bounds.Height / 2;
            for (var i = 0; i < anchors.Count - 1; i++)
            {
                if (center >= anchors[i] - Tolerance && center <= anchors[i + 1] + Tolerance)
                {
                    occupied.Add(i);
                    break;
                }
            }
        }
        return occupied.Count;
    }

    private static void AddBoxAnchors(List<ReportObjectSpec> boxes, GeometryAnalysis result)
    {
        result.XAnchors = Cluster(boxes.SelectMany(b => new[] { b.Bounds.Left, b.Bounds.Left + b.Bounds.Width }));
        result.YAnchors = Cluster(boxes.SelectMany(b => new[] { b.Bounds.Top, b.Bounds.Top + b.Bounds.Height }));
    }

    private static List<int> Cluster(IEnumerable<int> values)
    {
        var sorted = values.OrderBy(x => x).ToList();
        var result = new List<int>();
        foreach (var value in sorted)
        {
            if (result.Count == 0 || Math.Abs(result[^1] - value) > Tolerance)
                result.Add(value);
            else
                result[^1] = (result[^1] + value) / 2;
        }
        return result;
    }

    public static bool IsLine(ReportObjectSpec o) =>
        o.Type.Equals("LineObject", StringComparison.OrdinalIgnoreCase);

    public static bool IsBox(ReportObjectSpec o) =>
        o.Type.Equals("BoxObject", StringComparison.OrdinalIgnoreCase);

    public static bool IsGraphic(ReportObjectSpec o) => IsLine(o) || IsBox(o);

    public static bool IsContent(ReportObjectSpec o) =>
        !IsGraphic(o);

    private static bool IsHorizontal(ReportObjectSpec o) =>
        o.Bounds.Height <= Tolerance && o.Bounds.Width > Tolerance;

    private static bool IsVertical(ReportObjectSpec o) =>
        o.Bounds.Width <= Tolerance && o.Bounds.Height > Tolerance;
}
