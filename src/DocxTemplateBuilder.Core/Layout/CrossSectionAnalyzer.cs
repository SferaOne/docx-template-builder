using DocxTemplateBuilder.Core.Model;

namespace DocxTemplateBuilder.Core.Layout;

/// <summary>
/// Builds document-level IR from section-level decisions. Adjacent grid-like sections
/// are merged only when their horizontal topology is compatible.
/// </summary>
public sealed class CrossSectionAnalyzer
{
    private const int AnchorTolerance = 180;

    public DocumentLayoutIr Analyze(ReportSpec report, LayoutPlan sectionPlan)
    {
        var ir = new DocumentLayoutIr();
        PromoteExplicitSpanningTables(report, sectionPlan);
        PromoteAlignedSectionTables(report, sectionPlan);
        PromoteLogicalTables(report, sectionPlan);
        PromoteFormTables(report, sectionPlan);
        var pairs = report.Sections.Select(s => (Section:s, Plan:sectionPlan.Sections.First(p => p.Name == s.Name))).ToList();

        BuildRegion(pairs.Where(x => IsHeader(x.Section)).ToList(), ir.Header);
        BuildRegion(pairs.Where(x => !IsHeader(x.Section) && !IsFooter(x.Section)).ToList(), ir.Body);
        BuildRegion(pairs.Where(x => IsFooter(x.Section)).ToList(), ir.Footer);

        if (ir.Header.Count == 0) ir.Warnings.Add("No effective PageHeader content; Word HeaderPart will not be created.");
        if (ir.Footer.Count == 0) ir.Warnings.Add("No effective PageFooter content; Word FooterPart will not be created.");
        return ir;
    }

    private static void BuildRegion(List<(SectionSpec Section, SectionLayoutPlan Plan)> items, List<DocumentBlock> target)
    {
        DocumentBlock? current = null;

        foreach (var item in items)
        {
            var content = item.Section.Objects.Where(GeometryTopologyAnalyzer.IsContent).ToList();
            var hasEffectiveContent = content.Count > 0 ||
                                      item.Plan.Strategy is LayoutStrategy.FlowWithSeparators or LayoutStrategy.FramedBlock;
            if (!hasEffectiveContent) continue;

            var candidate = ToBlock(item.Section, item.Plan);

            if (current is not null && CanMerge(current, candidate))
            {
                current.Sections.AddRange(candidate.Sections);
                current.ObjectNames.AddRange(candidate.ObjectNames);
                current.Confidence = Math.Min(current.Confidence, candidate.Confidence);
                current.Evidence.Add("cross-section-continuation");
                foreach (var e in candidate.Evidence)
                    if (!current.Evidence.Contains(e)) current.Evidence.Add(e);
                continue;
            }

            target.Add(candidate);
            current = candidate;
        }
    }

    private static DocumentBlock ToBlock(SectionSpec section, SectionLayoutPlan plan)
    {
        var kind = plan.Strategy switch
        {
            LayoutStrategy.Include => DocumentBlockKind.Include,
            LayoutStrategy.Grid or LayoutStrategy.FallbackGrid => DocumentBlockKind.Table,
            LayoutStrategy.FramedBlock => DocumentBlockKind.FramedBlock,
            LayoutStrategy.FlowWithSeparators when section.Objects.All(GeometryTopologyAnalyzer.IsGraphic)
                => DocumentBlockKind.Separator,
            LayoutStrategy.FlowWithSeparators => DocumentBlockKind.Paragraph,
            LayoutStrategy.Empty => DocumentBlockKind.Empty,
            _ => DocumentBlockKind.Paragraph
        };

        return new DocumentBlock
        {
            Kind = kind,
            TableType = TableTypeFor(plan),
            Sections = new() { section.Name },
            ObjectNames = section.Objects.Where(GeometryTopologyAnalyzer.IsContent).Select(x => x.Name).ToList(),
            XAnchors = plan.XAnchors.ToList(),
            Confidence = plan.Confidence,
            Evidence = plan.Evidence.ToList(),
            PhysicalRegionId = plan.PhysicalRegionId,
            PhysicalRegionTop = plan.PhysicalRegionTop,
            PhysicalRegionBottom = plan.PhysicalRegionBottom,
            PhysicalRegionSource = plan.PhysicalRegionSource
        };
    }

    private static TableSemanticType TableTypeFor(SectionLayoutPlan plan) => plan.GeometryRole switch
    {
        "SpanningPhysicalTable" => TableSemanticType.PhysicalTable,
        "AlignedSectionTable" => TableSemanticType.AlignmentTable,
        "LogicalTableHeader" or "LogicalTableDetail" => TableSemanticType.LogicalTable,
        "FormTableRow" or "FormTableMergedRow" => TableSemanticType.FormTable,
        _ => TableSemanticType.None
    };

    private static bool CanMerge(DocumentBlock a, DocumentBlock b)
    {
        if (a.Kind != DocumentBlockKind.Table || b.Kind != DocumentBlockKind.Table)
            return false;
        // Table identity is semantic, not merely geometric. Two adjacent regions with
        // compatible X anchors are still different tables when one is an alignment table
        // and the other is a physical Box/Line table.
        if (a.TableType == TableSemanticType.None || a.TableType != b.TableType)
            return false;
        // Physical tables are geometry regions, not runs of similarly aligned Detail sections.
        // Never merge two distinct Box/Line regions merely because their X anchors match.
        if (a.TableType == TableSemanticType.PhysicalTable &&
            (string.IsNullOrEmpty(a.PhysicalRegionId) || a.PhysicalRegionId != b.PhysicalRegionId))
            return false;
        if (a.XAnchors.Count < 3 || b.XAnchors.Count < 3)
            return false;

        var matches = a.XAnchors.Count(x => b.XAnchors.Any(y => Math.Abs(x-y) <= AnchorTolerance));
        var denominator = Math.Min(a.XAnchors.Count, b.XAnchors.Count);
        return denominator > 0 && matches >= Math.Ceiling(denominator * 0.70);
    }



    /// <summary>
    /// Crystal frequently draws a table frame/vertical partitions in one Detail section and
    /// lets those objects extend through the following sections. Section-local analysis loses
    /// that topology. This pass projects long BoxObject/vertical LineObject geometry onto the
    /// subsequent sections using cumulative section heights.
    /// </summary>
    private static void PromoteExplicitSpanningTables(ReportSpec report, LayoutPlan plan)
    {
        // Convert section-local Crystal coordinates to one document Y axis first.  A BoxObject
        // defines an explicit geometry region; it does NOT mean "all following Details".
        var sectionTop = new Dictionary<string, int>(StringComparer.Ordinal);
        var y = 0;
        foreach (var section in report.Sections)
        {
            sectionTop[section.Name] = y;
            y += Math.Max(0, section.Height);
        }

        for (var i = 0; i < report.Sections.Count; i++)
        {
            var owner = report.Sections[i];
            var ownerTop = sectionTop[owner.Name];
            var boxes = owner.Objects.Where(GeometryTopologyAnalyzer.IsBox)
                .Where(x => x.Bounds.Height > owner.Height + 90)
                .OrderByDescending(x => x.Bounds.Height).ToList();

            foreach (var box in boxes)
            {
                var left = box.Bounds.Left;
                var right = box.Bounds.Left + box.Bounds.Width;
                var regionTop = ownerTop + box.Bounds.Top;
                var regionBottom = regionTop + box.Bounds.Height;

                // A physical table needs a real internal vertical partition belonging to the
                // same geometric region.  Its Y interval is evaluated in document coordinates.
                var verticals = owner.Objects.Where(GeometryTopologyAnalyzer.IsLine)
                    .Where(x => x.Bounds.Width <= 90 && x.Bounds.Height > owner.Height + 90)
                    .Where(x => x.Bounds.Left > left + 90 && x.Bounds.Left < right - 90)
                    .Where(x => IntervalsOverlap(ownerTop + x.Bounds.Top,
                                                  ownerTop + x.Bounds.Top + x.Bounds.Height,
                                                  regionTop, regionBottom, 90))
                    .Select(x => x.Bounds.Left).Distinct().OrderBy(x => x).ToList();
                if (verticals.Count == 0) continue;

                var anchors = new List<int> { left };
                anchors.AddRange(verticals);
                anchors.Add(right);
                var regionId = $"physical:{owner.Name}:{box.Name}:{regionTop}:{regionBottom}";

                for (var j = i; j < report.Sections.Count; j++)
                {
                    var section = report.Sections[j];
                    var top = sectionTop[section.Name];
                    var bottom = top + Math.Max(0, section.Height);
                    if (top >= regionBottom) break;
                    if (bottom <= regionTop) continue;
                    if (j > i && !IsDetail(section)) break;

                    // The section belongs to this table only while its document interval
                    // intersects the Box region. This is the table boundary invariant.
                    var p = plan.Sections.First(x => x.Name == section.Name);
                    p.Strategy = LayoutStrategy.Grid;
                    p.GeometryRole = "SpanningPhysicalTable";
                    p.PhysicalRegionId = regionId;
                    p.PhysicalRegionTop = regionTop;
                    p.PhysicalRegionBottom = regionBottom;
                    p.PhysicalRegionSource = box.Name;
                    p.Confidence = Math.Max(p.Confidence, 0.99);
                    p.XAnchors = anchors.ToList();
                    if (!p.Evidence.Contains("absolute-box-region-overlap"))
                        p.Evidence.Add("absolute-box-region-overlap");
                    if (!p.Evidence.Contains("spanning-box-and-vertical-partitions"))
                        p.Evidence.Add("spanning-box-and-vertical-partitions");

                    // Horizontal rules are evidence only when their absolute Y lies inside
                    // this physical region and their X range overlaps the Box.
                    var hasHorizontalBoundary = section.Objects.Where(GeometryTopologyAnalyzer.IsLine)
                        .Where(x => x.Bounds.Height <= 90 && x.Bounds.Width > 90)
                        .Any(x => HorizontallyOverlaps(x.Bounds.Left, x.Bounds.Left + x.Bounds.Width, left, right, 90) &&
                                  top + x.Bounds.Top >= regionTop - 90 && top + x.Bounds.Top <= regionBottom + 90);
                    if (hasHorizontalBoundary && !p.Evidence.Contains("row-boundary-from-horizontal-line"))
                        p.Evidence.Add("row-boundary-from-horizontal-line");
                }
            }
        }
    }

    private static bool IntervalsOverlap(int a1, int a2, int b1, int b2, int tolerance = 0) =>
        a2 >= b1 - tolerance && a1 <= b2 + tolerance;

    private static bool HorizontallyOverlaps(int a1, int a2, int b1, int b2, int tolerance = 0) =>
        a2 >= b1 - tolerance && a1 <= b2 + tolerance;

    /// <summary>
    /// Detects borderless tables spread over several consecutive Crystal sections. The key
    /// invariant is not object count but stable horizontal bands: content repeatedly starts in
    /// the same two or more column zones. This covers approval/signature blocks where each row
    /// is stored in a separate Detail section.
    /// </summary>
    private static void PromoteAlignedSectionTables(ReportSpec report, LayoutPlan plan)
    {
        var tolerance = Math.Max(120, (int)Math.Round(report.Page.ContentWidth * 0.015));
        for (var i = 0; i < report.Sections.Count; i++)
        {
            var seed = report.Sections[i];
            var seedContent = seed.Objects.Where(GeometryTopologyAnalyzer.IsContent).OrderBy(x => x.Bounds.Left).ToList();
            if (seedContent.Count != 2) continue;
            var a = seedContent[0].Bounds.Left;
            var b = seedContent[1].Bounds.Left;
            if (b - a < report.Page.ContentWidth * 0.35) continue;

            var matched = new List<int> { i };
            for (var j = i + 1; j < report.Sections.Count; j++)
            {
                var s = report.Sections[j];
                if (s.Objects.Count == 0) continue;
                if (!IsDetail(s)) break;
                var content = s.Objects.Where(GeometryTopologyAnalyzer.IsContent).ToList();
                if (content.Count == 0) continue;
                var leftZone = content.Any(x => Math.Abs(x.Bounds.Left - a) <= tolerance);
                var rightZone = content.Any(x => Math.Abs(x.Bounds.Left - b) <= tolerance);
                if (!leftZone || !rightZone) break;
                // Reject ordinary inline rows: the two zones must remain materially separated.
                matched.Add(j);
            }
            if (matched.Count < 3) continue;

            var anchors = new List<int> { Math.Max(0, a), (a + b) / 2, Math.Max(1, report.Page.ContentWidth) };
            // The split is the midpoint between the right edge of the left-column objects and
            // the start of the right column, which is more stable than the midpoint of starts.
            var leftEnds = matched.SelectMany(k => report.Sections[k].Objects.Where(GeometryTopologyAnalyzer.IsContent))
                .Where(x => x.Bounds.Left < b - tolerance).Select(x => x.Bounds.Left + x.Bounds.Width).ToList();
            if (leftEnds.Count > 0) anchors[1] = (Math.Min(b, leftEnds.Max()) + b) / 2;

            foreach (var k in matched)
            {
                var p = plan.Sections.First(x => x.Name == report.Sections[k].Name);
                // Never override an explicit physical table.
                if (p.GeometryRole == "SpanningPhysicalTable") continue;
                p.Strategy = LayoutStrategy.Grid;
                p.GeometryRole = "AlignedSectionTable";
                p.Confidence = Math.Max(p.Confidence, 0.93);
                p.XAnchors = anchors.ToList();
                if (!p.Evidence.Contains("stable-cross-section-column-bands"))
                    p.Evidence.Add("stable-cross-section-column-bands");
            }
            i = matched[^1];
        }
    }

    /// <summary>
    /// Detects borderless logical tables expressed by Crystal as a header row followed by
    /// a repeating Detail section. Crystal reports frequently use aligned objects without
    /// LineObject/BoxObject geometry, so section-local topology alone cannot see the table.
    /// </summary>
    private static void PromoteLogicalTables(ReportSpec report, LayoutPlan plan)
    {
        var tolerance = Math.Max(120, (int)Math.Round(report.Page.ContentWidth * 0.01));
        for (var i = 0; i + 1 < report.Sections.Count; i++)
        {
            var header = report.Sections[i];
            if (!IsLogicalHeader(header)) continue;

            // Empty Crystal sections (often an empty PageHeader between ReportHeader and
            // Detail) must not break the logical relation.
            var j = i + 1;
            while (j < report.Sections.Count &&
                   !report.Sections[j].Objects.Any(GeometryTopologyAnalyzer.IsContent)) j++;
            if (j >= report.Sections.Count) continue;
            var detail = report.Sections[j];
            if (!IsDetail(detail)) continue;

            var hp = plan.Sections.First(x => x.Name == header.Name);
            var dp = plan.Sections.First(x => x.Name == detail.Name);
            if (hp.Strategy != LayoutStrategy.Paragraph || dp.Strategy != LayoutStrategy.Paragraph) continue;

            var h = SingleVisualRow(header);
            var d = SingleVisualRow(detail);
            if (h is null || d is null || h.Count < 2 || h.Count != d.Count) continue;
            if (!HasHeaderSemantics(h) || !HasRepeatingDataSemantics(d)) continue;

            var startMatches = h.Zip(d).Count(x => Math.Abs(x.First.Bounds.Left - x.Second.Bounds.Left) <= tolerance);
            var endMatches = h.Zip(d).Count(x => Math.Abs((x.First.Bounds.Left + x.First.Bounds.Width) -
                                                           (x.Second.Bounds.Left + x.Second.Bounds.Width)) <= tolerance);
            var required = (int)Math.Ceiling(h.Count * 0.80);
            if (startMatches < required || endMatches < required) continue;

            var anchors = BuildLogicalAnchors(h, d, report.Page.ContentWidth, tolerance);
            hp.Strategy = LayoutStrategy.Grid;
            dp.Strategy = LayoutStrategy.Grid;
            hp.GeometryRole = "LogicalTableHeader";
            dp.GeometryRole = "LogicalTableDetail";
            hp.Confidence = dp.Confidence = 0.95;
            hp.XAnchors = anchors.ToList();
            dp.XAnchors = anchors.ToList();
            hp.Evidence.Add("logical-table-header-detail-alignment");
            hp.Evidence.Add("equal-column-count");
            dp.Evidence.Add("logical-table-header-detail-alignment");
            dp.Evidence.Add("repeating-detail-section");
        }
    }

    private static List<ReportObjectSpec>? SingleVisualRow(SectionSpec section)
    {
        var content = section.Objects.Where(GeometryTopologyAnalyzer.IsContent)
            .OrderBy(x => x.Bounds.Left).ToList();
        if (content.Count == 0) return null;
        var rows = SectionLayoutAnalyzer.GroupRows(content);
        return rows.Count == 1 ? rows[0].OrderBy(x => x.Bounds.Left).ToList() : null;
    }

    private static bool HasHeaderSemantics(IReadOnlyList<ReportObjectSpec> row) =>
        row.Count(x => x.Type.Contains("Text", StringComparison.OrdinalIgnoreCase) && string.IsNullOrWhiteSpace(x.Binding?.Name))
        >= Math.Ceiling(row.Count * 0.80);

    private static bool HasRepeatingDataSemantics(IReadOnlyList<ReportObjectSpec> row) =>
        row.Count(x => !string.IsNullOrWhiteSpace(x.Binding?.Name) ||
                       (!string.IsNullOrWhiteSpace(x.Text) && x.Text.Contains('{'))) >= Math.Ceiling(row.Count * 0.60);

    private static List<int> BuildLogicalAnchors(IReadOnlyList<ReportObjectSpec> header,
        IReadOnlyList<ReportObjectSpec> detail, int pageWidth, int tolerance)
    {
        var raw = new List<int> { 0, Math.Max(1, pageWidth) };
        foreach (var (h, d) in header.Zip(detail))
        {
            raw.Add((h.Bounds.Left + d.Bounds.Left) / 2);
            raw.Add((h.Bounds.Left + h.Bounds.Width + d.Bounds.Left + d.Bounds.Width) / 2);
        }
        raw.Sort();
        var result = new List<int>();
        foreach (var x in raw)
        {
            var clamped = Math.Max(0, Math.Min(pageWidth, x));
            if (result.Count == 0 || Math.Abs(result[^1] - clamped) > tolerance)
                result.Add(clamped);
            else
                result[^1] = (result[^1] + clamped) / 2;
        }
        return result;
    }


    /// <summary>
    /// Detects Crystal "form tables": long runs of Detail sections where labels start at
    /// one stable X coordinate and values start at another. Horizontal LineObjects are
    /// separators/borders, not evidence against a table. Full-width title rows inside the
    /// run are treated as merged cells.
    /// </summary>
    private static void PromoteFormTables(ReportSpec report, LayoutPlan plan)
    {
        var tolerance = Math.Max(120, (int)Math.Round(report.Page.ContentWidth * 0.01));
        var details = report.Sections
            .Select((s, i) => (Section: s, Index: i))
            .Where(x => IsDetail(x.Section))
            .ToList();

        // Find a dominant two-column split from label/value Detail rows. A qualifying row
        // has content on both sides and normally a TextObject label on the left.
        var candidates = new List<(int Index, int Split)>();
        foreach (var item in details)
        {
            var content = item.Section.Objects.Where(GeometryTopologyAnalyzer.IsContent)
                .OrderBy(x => x.Bounds.Left).ToList();
            if (content.Count < 2) continue;
            var left = content.First();
            if (!left.Type.Contains("Text", StringComparison.OrdinalIgnoreCase)) continue;
            var splitObj = content.Skip(1).FirstOrDefault(x => x.Bounds.Left > left.Bounds.Left + tolerance);
            if (splitObj is null) continue;
            // Ignore small inline continuations; form value columns are materially separated.
            if (splitObj.Bounds.Left - left.Bounds.Left < report.Page.ContentWidth * 0.20) continue;
            candidates.Add((item.Index, splitObj.Bounds.Left));
        }
        if (candidates.Count < 4) return;

        var split = candidates
            .GroupBy(x => (int)Math.Round(x.Split / (double)tolerance))
            .OrderByDescending(g => g.Count())
            .Select(g => (int)Math.Round(g.Average(x => x.Split)))
            .First();
        var matching = candidates.Where(x => Math.Abs(x.Split - split) <= tolerance).Select(x => x.Index).ToHashSet();
        if (matching.Count < 4) return;

        var first = matching.Min();
        var last = matching.Max();
        var anchors = new List<int> { 0, split, Math.Max(1, report.Page.ContentWidth) };

        // Include full-width heading rows between the first and last matching rows. They
        // become merged cells in the same Word table. Stop only at non-Detail boundaries.
        for (var i = first; i <= last; i++)
        {
            var section = report.Sections[i];
            if (!IsDetail(section)) continue;
            var content = section.Objects.Where(GeometryTopologyAnalyzer.IsContent).ToList();
            if (content.Count == 0) continue;

            var p = plan.Sections.First(x => x.Name == section.Name);
            // A BoxObject + spanning vertical LineObject is stronger evidence than the
            // generic label/value form heuristic. Never reinterpret a physical table row.
            if (p.GeometryRole == "SpanningPhysicalTable") continue;
            p.Strategy = LayoutStrategy.Grid;
            p.GeometryRole = matching.Contains(i) ? "FormTableRow" : "FormTableMergedRow";
            p.Confidence = Math.Max(p.Confidence, matching.Contains(i) ? 0.95 : 0.85);
            p.XAnchors = anchors.ToList();
            if (!p.Evidence.Contains("cross-section-form-table")) p.Evidence.Add("cross-section-form-table");
            if (matching.Contains(i) && !p.Evidence.Contains("stable-label-value-columns"))
                p.Evidence.Add("stable-label-value-columns");
        }
    }

    private static bool IsLogicalHeader(SectionSpec s) =>
        s.Kind.Contains("ReportHeader", StringComparison.OrdinalIgnoreCase) ||
        s.Kind.Contains("GroupHeader", StringComparison.OrdinalIgnoreCase);

    private static bool IsDetail(SectionSpec s) =>
        s.Kind.Contains("Detail", StringComparison.OrdinalIgnoreCase);

    private static bool IsHeader(SectionSpec s) =>
        s.Kind.Contains("PageHeader", StringComparison.OrdinalIgnoreCase);
    private static bool IsFooter(SectionSpec s) =>
        s.Kind.Contains("PageFooter", StringComparison.OrdinalIgnoreCase);
}
