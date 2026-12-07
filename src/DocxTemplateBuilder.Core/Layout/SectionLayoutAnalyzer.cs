using DocxTemplateBuilder.Core.Model;

namespace DocxTemplateBuilder.Core.Layout;

public sealed class SectionLayoutAnalyzer
{
    private readonly GeometryTopologyAnalyzer _geometry = new();

    public LayoutPlan Analyze(ReportSpec report)
    {
        var plan = new LayoutPlan();
        foreach (var section in report.Sections)
            plan.Sections.Add(AnalyzeSection(section));

        plan.Warnings.Add(
            "suppress=true is preserved because Crystal conditional suppression formulas are not yet available.");
        plan.Warnings.Add(
            "LineObject/BoxObject are geometry evidence only; they are never treated as table content.");
        return plan;
    }

    public SectionLayoutPlan AnalyzeSection(SectionSpec section)
    {
        var all = section.Objects.OrderBy(x => x.Bounds.Top).ThenBy(x => x.Bounds.Left).ToList();
        var content = all.Where(GeometryTopologyAnalyzer.IsContent).ToList();
        var geometry = _geometry.Analyze(section);

        var result = new SectionLayoutPlan
        {
            Name = section.Name,
            Kind = section.Kind,
            ObjectNames = all.Select(x => x.Name).ToList(),
            GeometryRole = geometry.Role.ToString(),
            Confidence = geometry.Confidence,
            XAnchors = geometry.XAnchors,
            YAnchors = geometry.YAnchors,
            Evidence = geometry.Evidence,
            DecorationObjects = geometry.DecorationObjects
        };

        var rows = GroupRows(content);
        result.Rows = rows.Select(r => new LayoutRowPlan
        {
            Top = r.Min(x => x.Bounds.Top),
            Bottom = r.Max(x => x.Bounds.Top + x.Bounds.Height),
            ObjectNames = r.Select(x => x.Name).ToList()
        }).ToList();

        if (content.Count == 0)
        {
            result.Strategy = geometry.Role == GeometryRole.Separator
                ? LayoutStrategy.FlowWithSeparators
                : LayoutStrategy.Empty;
            return result;
        }

        if (content.Count == 1 && content[0].Include is not null)
        {
            result.Strategy = LayoutStrategy.Include;
            return result;
        }

        if (geometry.Role == GeometryRole.Grid)
        {
            result.Strategy = LayoutStrategy.Grid;
            return result;
        }

        if (geometry.Role == GeometryRole.Frame)
        {
            result.Strategy = LayoutStrategy.FramedBlock;
            return result;
        }

        if (geometry.Role == GeometryRole.Separator)
        {
            result.Strategy = LayoutStrategy.FlowWithSeparators;
            return result;
        }

        if (rows.Count <= 1)
        {
            result.Strategy = LayoutStrategy.Paragraph;
            return result;
        }

        // Coordinate-only grid inference remains possible, but only without graphic evidence.
        if (LooksLikeRepeatedColumns(rows))
        {
            result.Strategy = LayoutStrategy.Grid;
            result.Evidence.Add("grid-from-repeated-content-columns");
            result.Confidence = Math.Max(result.Confidence, 0.65);
            return result;
        }

        result.Strategy = LayoutStrategy.Paragraph;
        return result;
    }

    public static List<List<ReportObjectSpec>> GroupRows(IReadOnlyList<ReportObjectSpec> objects)
    {
        var rows = new List<List<ReportObjectSpec>>();
        foreach (var obj in objects.OrderBy(x => x.Bounds.Top).ThenBy(x => x.Bounds.Left))
        {
            var top = obj.Bounds.Top;
            var bottom = obj.Bounds.Top + Math.Max(1, obj.Bounds.Height);
            var center = (top + bottom) / 2.0;

            var row = rows.FirstOrDefault(r =>
            {
                var rt = r.Min(x => x.Bounds.Top);
                var rb = r.Max(x => x.Bounds.Top + Math.Max(1, x.Bounds.Height));
                var overlap = Math.Min(rb, bottom) - Math.Max(rt, top);
                var minHeight = Math.Min(rb - rt, bottom - top);
                return (overlap > 0 && overlap >= minHeight * 0.35) || (center >= rt && center <= rb);
            });

            if (row is null)
            {
                row = new List<ReportObjectSpec>();
                rows.Add(row);
            }
            row.Add(obj);
        }

        foreach (var row in rows)
            row.Sort((a, b) => a.Bounds.Left.CompareTo(b.Bounds.Left));
        return rows.OrderBy(r => r.Min(x => x.Bounds.Top)).ToList();
    }

    private static bool LooksLikeRepeatedColumns(IReadOnlyList<List<ReportObjectSpec>> rows)
    {
        if (rows.Count < 2) return false;
        var useful = rows.Where(r => r.Count >= 2).ToList();
        if (useful.Count < 2) return false;

        const int tolerance = 180;
        var anchors = useful[0].Select(x => x.Bounds.Left).ToList();
        var matches = 0;
        foreach (var row in useful.Skip(1))
            matches += row.Count(o => anchors.Any(a => Math.Abs(a - o.Bounds.Left) <= tolerance));

        return matches >= 2;
    }
}
