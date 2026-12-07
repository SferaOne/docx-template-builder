using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxTemplateBuilder.Core.Layout;
using DocxTemplateBuilder.Core.Model;

namespace DocxTemplateBuilder.Docx;

public sealed class DocxTemplateBuilder
{
    private readonly SectionLayoutAnalyzer _analyzer = new();

    public (LayoutPlan Plan, DocumentLayoutIr Ir) Build(ReportSpec report, string outputPath)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(outputPath))!);
        var plan = _analyzer.Analyze(report);
        var ir = new CrossSectionAnalyzer().Analyze(report, plan);

        using var doc = WordprocessingDocument.Create(outputPath, WordprocessingDocumentType.Document);
        var main = doc.AddMainDocumentPart();
        main.Document = new Document(new Body());
        AddStyles(main);

        var body = main.Document.Body!;

        // Page headers/footers are rendered into real Word header/footer parts.
        var headerNames = ir.Header.SelectMany(x => x.Sections).ToHashSet();
        var footerNames = ir.Footer.SelectMany(x => x.Sections).ToHashSet();
        var headerSections = report.Sections.Where(s => headerNames.Contains(s.Name)).ToList();
        var footerSections = report.Sections.Where(s => footerNames.Contains(s.Name)).ToList();

        var sectPr = BuildSectionProperties(report.Page);
        if (headerSections.Count > 0)
            AttachHeader(main, sectPr, headerSections, report.Page, plan);
        if (footerSections.Count > 0)
            AttachFooter(main, sectPr, footerSections, report.Page, plan);

        // IR owns table segmentation. The renderer must not rediscover a spanning table from
        // BoxObject/Detail adjacency: doing that was the source of the incorrect borders.
        foreach (var block in ir.Body)
            RenderDocumentBlock(body, block, report, plan);

        body.Append(sectPr);
        main.Document.Save();
        return (plan, ir);
    }

    private void RenderDocumentBlock(OpenXmlCompositeElement parent, DocumentBlock block, ReportSpec report, LayoutPlan plan)
    {
        var sections = block.Sections.Select(n => report.Sections.First(s => s.Name == n)).ToList();

        if (block.Kind == DocumentBlockKind.Table &&
            (sections.Count > 1 || block.TableType == TableSemanticType.PhysicalTable))
        {
            // Keep Crystal section order. A logical table is commonly ReportHeader (column
            // labels) + Detail (repeating row); sorting all objects globally by Top would
            // incorrectly place Detail before a header whose local Top is greater than zero.
            switch (block.TableType)
            {
                case TableSemanticType.PhysicalTable:
                    parent.Append(RenderSpanningPhysicalTable(report, block, sections, report.Page.ContentWidth));
                    break;
                case TableSemanticType.AlignmentTable:
                case TableSemanticType.FormTable:
                    parent.Append(RenderFormTableSections(sections, report.Page.ContentWidth, block.XAnchors));
                    break;
                default:
                    parent.Append(RenderGridSections(sections, report.Page.ContentWidth, block.XAnchors));
                    break;
            }
            return;
        }

        foreach (var section in sections)
        {
            if (section.Behavior.NewPageBefore && parent.ChildElements.Count > 0)
                parent.Append(PageBreakParagraph());
            RenderSection(parent, section, report.Page, plan);
            if (section.Behavior.NewPageAfter)
                parent.Append(PageBreakParagraph());
        }
    }

    private void RenderSection(OpenXmlCompositeElement parent, SectionSpec section, PageSpec page, LayoutPlan plan)
    {
        var sectionPlan = plan.Sections.First(x => x.Name == section.Name);
        var objects = section.Objects
            .Where(GeometryTopologyAnalyzer.IsContent)
            .OrderBy(x => x.Bounds.Top)
            .ThenBy(x => x.Bounds.Left)
            .ToList();

        switch (sectionPlan.Strategy)
        {
            case LayoutStrategy.Empty:
                return;

            case LayoutStrategy.Include:
                parent.Append(RenderIncludeParagraph(objects[0], section));
                return;

            case LayoutStrategy.Paragraph:
                RenderFlowSection(parent, section, objects, page.ContentWidth);
                return;

            case LayoutStrategy.Grid:
            case LayoutStrategy.FallbackGrid:
                parent.Append(RenderGrid(objects, page.ContentWidth, sectionPlan.XAnchors));
                return;

            case LayoutStrategy.FramedBlock:
                parent.Append(RenderFramedBlock(objects, page.ContentWidth));
                return;

            case LayoutStrategy.FlowWithSeparators:
                RenderFlowSection(parent, section, objects, page.ContentWidth);
                RenderSeparators(parent, section);
                return;
        }
    }

    private static Table RenderIncludeParagraph(ReportObjectSpec obj, SectionSpec section)
    {
        var table = CreateGeometryContainer(section.Height);
        var cell = table.Descendants<TableCell>().First();
        AddTopOffset(cell, obj.Bounds.Top);
        var p = BaseParagraph(obj);
        AppendTextRun(p, IncludeText(obj), obj);
        cell.Append(p);
        return table;
    }

    private static void RenderFlowSection(OpenXmlCompositeElement parent, SectionSpec section,
        IReadOnlyList<ReportObjectSpec> objects, int pageWidth)
    {
        var container = CreateGeometryContainer(section.Height);
        var cell = container.Descendants<TableCell>().First();
        var rows = SectionLayoutAnalyzer.GroupRows(objects);
        var cursorY = 0;
        foreach (var row in rows)
        {
            var top = row.Min(x => x.Bounds.Top);
            if (top > cursorY) AddTopOffset(cell, top - cursorY);
            cell.Append(RenderInlineParagraph(row, pageWidth));
            cursorY = Math.Max(cursorY, row.Max(x => x.Bounds.Top + Math.Max(1, x.Bounds.Height)));
        }
        parent.Append(container);
    }

    private static Table CreateGeometryContainer(int height)
    {
        var table = new Table();
        table.Append(new TableProperties(
            new TableWidth { Type = TableWidthUnitValues.Pct, Width = "5000" },
            new TableLayout { Type = TableLayoutValues.Fixed }, NilTableBorders()));
        var row = new TableRow();
        if (height > 0)
            row.Append(new TableRowProperties(new TableRowHeight {
                Val=(UInt32Value)(uint)Math.Max(1,height),
                HeightType=HeightRuleValues.AtLeast }));
        var cell = new TableCell(new TableCellProperties(
            new TableCellVerticalAlignment { Val=TableVerticalAlignmentValues.Top },
            NilCellBorders(),
            new TableCellMargin(
                new TopMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                new BottomMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                new TableCellLeftMargin { Width = Convert.ToInt16("0") },
                new TableCellRightMargin { Width = Convert.ToInt16("0") })));
        row.Append(cell); table.Append(row); return table;
    }

    private static void AddTopOffset(TableCell cell, int twips)
    {
        if (twips <= 0) return;
        cell.Append(new Paragraph(new ParagraphProperties(
            new SpacingBetweenLines { Before="0", After=twips.ToString() })));
    }

    private static void SetParagraphSpaceBefore(Paragraph paragraph, int twips)
    {
        if (twips <= 0) return;
        var pp = paragraph.GetFirstChild<ParagraphProperties>();
        if (pp is null)
        {
            pp = new ParagraphProperties();
            paragraph.PrependChild(pp);
        }

        var spacing = pp.GetFirstChild<SpacingBetweenLines>();
        if (spacing is null)
        {
            spacing = new SpacingBetweenLines { After = "0" };
            pp.Append(spacing);
        }
        spacing.Before = twips.ToString();
    }

    private static Paragraph RenderInlineParagraph(IReadOnlyList<ReportObjectSpec> row, int pageWidth, int originX = 0)
    {
        var first = row.First();
        var p = BaseParagraph(first);
        var pp = p.GetFirstChild<ParagraphProperties>()!;

        // Crystal coordinates are page-absolute. Once content has been assigned to a
        // table cell, horizontal positioning must be cell-local; otherwise the page X
        // coordinate is applied a second time as a paragraph indent inside the cell.
        var firstLocalLeft = Math.Max(0, first.Bounds.Left - originX);
        // Tiny residual offsets are Crystal cell padding, not semantic paragraph indents.
        var paddingTolerance = Math.Max(60, (int)Math.Round(pageWidth * 0.015));
        if (firstLocalLeft > paddingTolerance)
            pp.Append(new Indentation { Left = firstLocalLeft.ToString() });
        if (row.Count == 1 && pageWidth > 0)
        {
            var right = Math.Max(0, pageWidth - firstLocalLeft - first.Bounds.Width);
            var indent = pp.GetFirstChild<Indentation>();
            if (indent == null) pp.Append(new Indentation { Right = right.ToString() });
            else indent.Right = right.ToString();
        }

        // Preserve Crystal horizontal positions using Word tab stops instead of a table.
        var tabs = new Tabs();
        foreach (var obj in row.Skip(1))
        {
            var pos = Math.Max(0, obj.Bounds.Left - originX);
            tabs.Append(new TabStop
            {
                Val = TabStopValues.Left,
                Position = pos
            });
        }
        if (tabs.ChildElements.Count > 0)
            pp.Append(tabs);

        for (var i = 0; i < row.Count; i++)
        {
            var obj = row[i];
            if (i > 0)
                p.Append(new Run(new TabChar()));

            AppendObjectContent(p, obj);
        }

        return p;
    }

    private static Table RenderFormTableSections(IReadOnlyList<SectionSpec> sections, int pageWidth,
        IReadOnlyList<int>? topologyAnchors = null)
    {
        // xAnchors are absolute Crystal coordinates, not Word grid widths.  In an
        // AlignedSectionTable the first anchor is the left edge of the table itself.
        // Treating it as an extra grid column creates a phantom leading cell and shifts
        // every following cell boundary (e.g. 195 | 4948 | 10488 became three columns
        // 195 | 4753 | 5540 instead of two columns 4753 | 5540).
        var anchors = topologyAnchors is { Count: >= 3 }
            ? NormalizeTableBoundaries(topologyAnchors, pageWidth)
            : new List<int> { 0, pageWidth / 3, pageWidth };
        var tableLeft = anchors[0];
        var tableRight = anchors[^1];
        var tableWidth = Math.Max(1, tableRight - tableLeft);
        var split = anchors.Count >= 3 ? anchors[1] : tableLeft + tableWidth / 3;

        var table = new Table();
        table.Append(new TableProperties(
            new TableWidth { Type = TableWidthUnitValues.Dxa, Width = tableWidth.ToString() },
            new TableIndentation { Type = TableWidthUnitValues.Dxa, Width = tableLeft },
            new TableLayout { Type = TableLayoutValues.Fixed },
            NilTableBorders()));
        var grid = new TableGrid();
        for (var i = 0; i < anchors.Count - 1; i++)
            grid.Append(new GridColumn { Width = Math.Max(1, anchors[i + 1] - anchors[i]).ToString() });
        table.Append(grid);

        foreach (var section in sections)
        {
            var objects = section.Objects.Where(GeometryTopologyAnalyzer.IsContent).ToList();
            foreach (var visualRow in SectionLayoutAnalyzer.GroupRows(objects))
            {
                var left = visualRow.Where(x => x.Bounds.Left < split).OrderBy(x => x.Bounds.Left).ToList();
                var right = visualRow.Where(x => x.Bounds.Left >= split).OrderBy(x => x.Bounds.Left).ToList();
                var tr = new TableRow();
                var height = visualRow.Max(x => Math.Max(1, x.Bounds.Height));
                tr.Append(new TableRowProperties(new TableRowHeight {
                    Val=(UInt32Value)(uint)height, HeightType=HeightRuleValues.AtLeast }));

                // A single wide object is a section title: span the complete form table.
                if (right.Count == 0 && left.Count == 1 && left[0].Bounds.Width >= pageWidth * 0.60)
                {
                    tr.Append(CreateGroupedCell(left, anchors.Count - 1, tableWidth, tableLeft));
                }
                else
                {
                    var leftOrigin = anchors[0];
                    var rightOrigin = split;
                    var leftWidth = Math.Max(1, split - leftOrigin);
                    var rightWidth = Math.Max(1, anchors[^1] - split);
                    tr.Append(CreateGroupedCell(left, 1, leftWidth, leftOrigin));
                    tr.Append(CreateGroupedCell(right, Math.Max(1, anchors.Count - 2), rightWidth, rightOrigin));
                }
                table.Append(tr);
            }
        }
        return table;
    }

    private static TableCell CreateGroupedCell(IReadOnlyList<ReportObjectSpec> objects, int span, int cellWidth, int originX)
    {
        // AlignmentTable is a layout construct, not a visible Crystal table.
        // Explicit cell-level Nil borders are required: table-level Nil borders alone
        // may still inherit/render cell edges in Word/LibreOffice.
        var tcPr = new TableCellProperties(NilCellBorders());
        if (span > 1) tcPr.Append(new GridSpan { Val = span });
        var tc = new TableCell(tcPr);
        if (objects.Count == 0)
        {
            tc.Append(new Paragraph());
            return tc;
        }
        tc.Append(RenderInlineParagraph(objects.OrderBy(x => x.Bounds.Left).ToList(), Math.Max(1, cellWidth), originX));
        return tc;
    }


    private static Table RenderSpanningPhysicalTable(ReportSpec report, DocumentBlock block,
        IReadOnlyList<SectionSpec> sections, int pageWidth)
    {
        if (sections.Count == 0) return new Table();

        var owner = sections.FirstOrDefault(s => s.Objects.Any(x =>
            GeometryTopologyAnalyzer.IsBox(x) && x.Name == block.PhysicalRegionSource)) ?? sections[0];
        var box = owner.Objects.Where(GeometryTopologyAnalyzer.IsBox)
            .Where(x => block.PhysicalRegionSource is null || x.Name == block.PhysicalRegionSource)
            .OrderByDescending(x => x.Bounds.Height).First();
        var tableLeft = box.Bounds.Left;
        var tableRight = box.Bounds.Left + box.Bounds.Width;

        // Build document Y coordinates once. They are used only for geometry membership;
        // paragraph/cell positioning remains local to the cell.
        var sectionTop = new Dictionary<string, int>(StringComparer.Ordinal);
        var y = 0;
        foreach (var s in report.Sections)
        {
            sectionTop[s.Name] = y;
            y += Math.Max(0, s.Height);
        }
        var ownerTop = sectionTop[owner.Name];
        var regionTop = block.PhysicalRegionTop ?? ownerTop + box.Bounds.Top;
        var regionBottom = block.PhysicalRegionBottom ?? regionTop + box.Bounds.Height;

        var verticalLines = owner.Objects.Where(GeometryTopologyAnalyzer.IsLine)
            .Where(x => x.Bounds.Width <= 90 && x.Bounds.Height > owner.Height + 90)
            .Where(x => x.Bounds.Left > tableLeft + 30 && x.Bounds.Left < tableRight - 30)
            .Where(x => AbsoluteIntervalsOverlap(ownerTop + x.Bounds.Top,
                ownerTop + x.Bounds.Top + x.Bounds.Height, regionTop, regionBottom, 90))
            .OrderBy(x => x.Bounds.Left).ToList();
        var verticals = verticalLines.Select(x => x.Bounds.Left).Distinct().ToList();
        var anchors = new List<int> { tableLeft };
        anchors.AddRange(verticals);
        anchors.Add(tableRight);

        var tableWidth = Math.Max(1, tableRight - tableLeft);
        var table = new Table();
        table.Append(new TableProperties(
            new TableWidth { Type = TableWidthUnitValues.Dxa, Width = tableWidth.ToString() },
            new TableIndentation { Type = TableWidthUnitValues.Dxa, Width = tableLeft },
            new TableLayout { Type = TableLayoutValues.Fixed },
            BordersFromBox(box)));
        var grid = new TableGrid();
        for (var i = 0; i < anchors.Count - 1; i++)
            grid.Append(new GridColumn { Width = Math.Max(1, anchors[i + 1] - anchors[i]).ToString() });
        table.Append(grid);

        // Materialize only actual member bands of this physical region.  A Crystal BoxObject
        // can span beyond the sum of section heights reported by the extracted model (for
        // example because of Crystal band/suppression semantics).  Therefore the terminal
        // Box border must be attached to the first/last materialized member row, not only
        // to a row whose reconstructed absolute Y happens to intersect box.Bottom.
        var materializedSections = sections
            .Where(section =>
            {
                var absTop = sectionTop[section.Name];
                var absBottom = absTop + Math.Max(0, section.Height);
                return AbsoluteIntervalsOverlap(absTop, absBottom, regionTop, regionBottom) &&
                       section.Objects.Any(GeometryTopologyAnalyzer.IsContent);
            })
            .ToList();

        for (var si = 0; si < materializedSections.Count; si++)
        {
            var section = materializedSections[si];
            var absTop = sectionTop[section.Name];
            var absBottom = absTop + Math.Max(0, section.Height);

            var content = section.Objects.Where(GeometryTopologyAnalyzer.IsContent)
                .OrderBy(x => x.Bounds.Top).ThenBy(x => x.Bounds.Left).ToList();

            var tr = new TableRow();
            if (section.Height > 0)
                tr.Append(new TableRowProperties(new TableRowHeight
                {
                    Val = (UInt32Value)(uint)Math.Max(1, section.Height),
                    HeightType = HeightRuleValues.AtLeast
                }));

            // Horizontal rules are mapped by their real absolute Y. A rule near the section
            // start is the top boundary of this row; a rule near its end is the bottom boundary.
            var horizontal = section.Objects.Where(GeometryTopologyAnalyzer.IsLine)
                .Where(x => x.Bounds.Height <= 90 && x.Bounds.Width > 90)
                .Where(x => HorizontallyOverlaps(x, tableLeft, tableRight))
                .Where(x => absTop + x.Bounds.Top >= regionTop - 90 &&
                            absTop + x.Bounds.Top <= regionBottom + 90)
                .ToList();
            var topRule = horizontal.Any(x => Math.Abs((absTop + x.Bounds.Top) - absTop) <= 120);
            var bottomRule = horizontal.Any(x => Math.Abs((absTop + x.Bounds.Top) - absBottom) <= 120);

            // The first/last materialized row are the logical endpoints of this PhysicalTable.
            // Prefer exact absolute-Y intersection, but fall back to region membership order.
            // This is required for spanning Crystal BoxObjects whose extracted height can be
            // greater than the cumulative heights of the participating Detail sections.
            var touchesTop = si == 0 ||
                             (absTop <= regionTop + 120 && absBottom >= regionTop - 120);
            var touchesBottom = si == materializedSections.Count - 1 ||
                                (absTop <= regionBottom + 120 && absBottom >= regionBottom - 120);

            var merged = content.Count == 1 &&
                         content[0].Bounds.Width >= tableWidth * 0.75 &&
                         content[0].Bounds.Left <= tableLeft + Math.Max(120, tableWidth / 50);
            if (merged)
            {
                tr.Append(CreatePhysicalCell(content, anchors.Count - 1, tableWidth, tableLeft,
                    drawLeft: touchesTop || touchesBottom || BoxHasSide(box, "left"),
                    drawRight: touchesTop || touchesBottom || BoxHasSide(box, "right"),
                    topRule: topRule || (touchesTop && BoxHasSide(box, "top")),
                    bottomRule: bottomRule || (touchesBottom && BoxHasSide(box, "bottom"))));
            }
            else
            {
                for (var c = 0; c < anchors.Count - 1; c++)
                {
                    var left = anchors[c];
                    var right = anchors[c + 1];
                    var cellObjects = content.Where(x => ObjectBelongsToCell(x, left, right, c == anchors.Count - 2))
                        .OrderBy(x => x.Bounds.Left).ToList();

                    // Internal vertical border exists only where the actual Crystal vertical
                    // line crosses this row's absolute Y interval.
                    var rightIsOuter = c == anchors.Count - 2;
                    var rightBoundaryExists = rightIsOuter
                        ? BoxHasSide(box, "right")
                        : verticalLines.Any(v => Math.Abs(v.Bounds.Left - right) <= 90 &&
                            AbsoluteIntervalsOverlap(ownerTop + v.Bounds.Top,
                                ownerTop + v.Bounds.Top + v.Bounds.Height,
                                absTop, absBottom, 30));
                    var leftBoundaryExists = c == 0 && BoxHasSide(box, "left");

                    tr.Append(CreatePhysicalCell(cellObjects, 1, right - left, left,
                        drawLeft: leftBoundaryExists,
                        drawRight: rightBoundaryExists,
                        topRule: topRule || (touchesTop && BoxHasSide(box, "top")),
                        bottomRule: bottomRule || (touchesBottom && BoxHasSide(box, "bottom"))));
                }
            }
            table.Append(tr);
        }

        // Finalize the outer frame after every row/cell has been materialized.
        // Word resolves table and cell borders independently; a cell-level Nil bottom can
        // suppress the table-level bottom border.  Therefore the physical BoxObject frame
        // must be projected explicitly onto the perimeter cells as the final operation.
        ApplyPhysicalBoxPerimeter(table, box);

        return table;
    }

    private static void ApplyPhysicalBoxPerimeter(Table table, ReportObjectSpec box)
    {
        var rows = table.Elements<TableRow>().ToList();
        if (rows.Count == 0) return;

        for (var r = 0; r < rows.Count; r++)
        {
            var cells = rows[r].Elements<TableCell>().ToList();
            if (cells.Count == 0) continue;

            for (var c = 0; c < cells.Count; c++)
            {
                var tcPr = cells[c].GetFirstChild<TableCellProperties>();
                if (tcPr is null)
                {
                    tcPr = new TableCellProperties();
                    cells[c].PrependChild(tcPr);
                }

                var borders = tcPr.GetFirstChild<TableCellBorders>();
                if (borders is null)
                {
                    borders = new TableCellBorders();
                    tcPr.Append(borders);
                }

                if (r == 0 && BoxHasSide(box, "top"))
                    ReplaceBorder(borders, borders.TopBorder, new TopBorder { Val = BorderValues.Single, Size = 4, Color = "000000" });
                if (r == rows.Count - 1 && BoxHasSide(box, "bottom"))
                    ReplaceBorder(borders, borders.BottomBorder, new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "000000" });
                if (c == 0 && BoxHasSide(box, "left"))
                    ReplaceBorder(borders, borders.LeftBorder, new LeftBorder { Val = BorderValues.Single, Size = 4, Color = "000000" });
                if (c == cells.Count - 1 && BoxHasSide(box, "right"))
                    ReplaceBorder(borders, borders.RightBorder, new RightBorder { Val = BorderValues.Single, Size = 4, Color = "000000" });
            }
        }
    }

    private static void ReplaceBorder<T>(TableCellBorders borders, T? existing, T replacement) where T : OpenXmlElement
    {
        existing?.Remove();
        borders.Append(replacement);
    }

    private static bool AbsoluteIntervalsOverlap(int a1, int a2, int b1, int b2, int tolerance = 0) =>
        a2 >= b1 - tolerance && a1 <= b2 + tolerance;

    private static bool BoxHasSide(ReportObjectSpec box, string side)
    {
        var border = box.Style?.Border;
        var value = side switch
        {
            "top" => border?.Top,
            "bottom" => border?.Bottom,
            "left" => border?.Left,
            "right" => border?.Right,
            _ => null
        };
        return !string.IsNullOrWhiteSpace(value) &&
               !value.Equals("NoLine", StringComparison.OrdinalIgnoreCase) &&
               !value.Equals("None", StringComparison.OrdinalIgnoreCase);
    }

    private static TableBorders BordersFromBox(ReportObjectSpec box) => new(
        new TopBorder { Val = BoxHasSide(box, "top") ? BorderValues.Single : BorderValues.Nil, Size = 4, Color = "000000" },
        new LeftBorder { Val = BoxHasSide(box, "left") ? BorderValues.Single : BorderValues.Nil, Size = 4, Color = "000000" },
        new BottomBorder { Val = BoxHasSide(box, "bottom") ? BorderValues.Single : BorderValues.Nil, Size = 4, Color = "000000" },
        new RightBorder { Val = BoxHasSide(box, "right") ? BorderValues.Single : BorderValues.Nil, Size = 4, Color = "000000" },
        new InsideHorizontalBorder { Val = BorderValues.Nil },
        new InsideVerticalBorder { Val = BorderValues.Nil });

    private static void RemoveSyntheticOuterFrame(Table table)
    {
        var tblPr = table.GetFirstChild<TableProperties>();
        if (tblPr is null)
        {
            tblPr = new TableProperties();
            table.PrependChild(tblPr);
        }

        tblPr.RemoveAllChildren<TableBorders>();
        tblPr.Append(NilTableBorders());

        var rows = table.Elements<TableRow>().ToList();
        for (var r = 0; r < rows.Count; r++)
        {
            var cells = rows[r].Elements<TableCell>().ToList();
            for (var c = 0; c < cells.Count; c++)
            {
                var tcPr = cells[c].GetFirstChild<TableCellProperties>();
                if (tcPr is null)
                {
                    tcPr = new TableCellProperties();
                    cells[c].PrependChild(tcPr);
                }

                var borders = tcPr.GetFirstChild<TableCellBorders>();
                if (borders is null) continue;

                // Explicit Crystal LineObjects may define internal horizontal/vertical
                // rules.  Only the four OUTER sides are suppressed here.
                if (r == 0)
                {
                    borders.TopBorder?.Remove();
                    borders.PrependChild(new TopBorder { Val = BorderValues.Nil });
                }
                if (r == rows.Count - 1)
                {
                    borders.BottomBorder?.Remove();
                    borders.AppendChild(new BottomBorder { Val = BorderValues.Nil });
                }
                if (c == 0)
                {
                    borders.LeftBorder?.Remove();
                    borders.PrependChild(new LeftBorder { Val = BorderValues.Nil });
                }
                if (c == cells.Count - 1)
                {
                    borders.RightBorder?.Remove();
                    borders.AppendChild(new RightBorder { Val = BorderValues.Nil });
                }
            }
        }
    }

    private static bool ObjectBelongsToCell(ReportObjectSpec obj, int left, int right, bool last)
    {
        var center = obj.Bounds.Left + obj.Bounds.Width / 2;
        return center >= left && (last ? center <= right : center < right);
    }

    private static bool HorizontallyOverlaps(ReportObjectSpec line, int left, int right)
    {
        var lineLeft = line.Bounds.Left;
        var lineRight = line.Bounds.Left + line.Bounds.Width;
        return lineRight >= left - 90 && lineLeft <= right + 90;
    }

    private static TableBorders SingleTableBorders() => new(
        new TopBorder { Val = BorderValues.Single, Size = 4, Color = "000000" },
        new LeftBorder { Val = BorderValues.Single, Size = 4, Color = "000000" },
        new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "000000" },
        new RightBorder { Val = BorderValues.Single, Size = 4, Color = "000000" },
        new InsideHorizontalBorder { Val = BorderValues.Nil },
        new InsideVerticalBorder { Val = BorderValues.Nil });

    private static TopBorder SingleTop() => new() { Val = BorderValues.Single, Size = 4, Color = "000000" };
    private static LeftBorder SingleLeft() => new() { Val = BorderValues.Single, Size = 4, Color = "000000" };
    private static BottomBorder SingleBottom() => new() { Val = BorderValues.Single, Size = 4, Color = "000000" };
    private static RightBorder SingleRight() => new() { Val = BorderValues.Single, Size = 4, Color = "000000" };

    private static TableCell CreatePhysicalCell(IReadOnlyList<ReportObjectSpec> objects, int span, int cellWidth,
        int originX, bool drawLeft, bool drawRight, bool topRule, bool bottomRule)
    {
        var tcPr = new TableCellProperties(
            new TableCellWidth { Type = TableWidthUnitValues.Dxa, Width = Math.Max(1, cellWidth).ToString() },
            new TableCellVerticalAlignment { Val = TableVerticalAlignmentValues.Top },
            new TableCellMargin(
                new TopMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                new BottomMargin { Width = "0", Type = TableWidthUnitValues.Dxa },
                new TableCellLeftMargin { Width = Convert.ToInt16("0") },
                new TableCellRightMargin { Width = Convert.ToInt16("0") }));
        if (span > 1) tcPr.Append(new GridSpan { Val = span });

        // Physical topology wins over paragraph geometry. Horizontal Crystal rules become
        // row/cell borders, the spanning vertical LineObject becomes the inter-column border,
        // while BoxObject is used only as a geometry container, not as a visible frame.
        tcPr.Append(new TableCellBorders(
            new TopBorder { Val = topRule ? BorderValues.Single : BorderValues.Nil, Size = 4, Color = "000000" },
            new LeftBorder { Val = drawLeft ? BorderValues.Single : BorderValues.Nil, Size = 4, Color = "000000" },
            new BottomBorder { Val = bottomRule ? BorderValues.Single : BorderValues.Nil, Size = 4, Color = "000000" },
            new RightBorder { Val = drawRight ? BorderValues.Single : BorderValues.Nil, Size = 4, Color = "000000" }));

        // Crystal often expresses the grey heading fill on the TextObject itself rather than
        // on the section. Promote that fill to the Word cell so it spans the complete merged row.
        var fill = objects.Select(x => NormalizeHex(x.Style?.Border?.Background?.Hex))
            .FirstOrDefault(x => x is not null && x != "FFFFFF");
        if (fill is not null)
            tcPr.Append(new Shading { Val = ShadingPatternValues.Clear, Fill = fill });

        var tc = new TableCell(tcPr);
        if (objects.Count == 0)
        {
            tc.Append(new Paragraph());
            return tc;
        }

        // Physical-table cells use cell-local Y coordinates. Do not materialize a Crystal
        // top offset as an empty Word paragraph: every <w:p> is a real paragraph and was
        // therefore introducing an artificial carriage return before Jinja placeholders.
        // Apply meaningful vertical gaps to the paragraph itself; tiny Crystal offsets are
        // just text padding/alignment noise and are normalized to zero.
        const int physicalCellVerticalOffsetTolerance = 60; // twips (~1 mm)
        var rows = SectionLayoutAnalyzer.GroupRows(objects.ToList());
        var cursorY = 0;
        foreach (var row in rows)
        {
            var top = row.Min(x => x.Bounds.Top);
            var localGap = Math.Max(0, top - cursorY);
            var paragraph = RenderInlineParagraph(
                row.OrderBy(x => x.Bounds.Left).ToList(),
                Math.Max(1, cellWidth),
                originX);

            if (localGap > physicalCellVerticalOffsetTolerance)
                SetParagraphSpaceBefore(paragraph, localGap);

            tc.Append(paragraph);
            cursorY = Math.Max(cursorY, row.Max(x => x.Bounds.Top + Math.Max(1, x.Bounds.Height)));
        }
        return tc;
    }

    private static Table RenderGridSections(IReadOnlyList<SectionSpec> sections, int pageWidth,
        IReadOnlyList<int>? topologyAnchors = null)
    {
        var rows = sections.SelectMany(section =>
                SectionLayoutAnalyzer.GroupRows(section.Objects.Where(GeometryTopologyAnalyzer.IsContent).ToList()))
            .ToList();
        var objects = rows.SelectMany(x => x).ToList();
        var anchors = topologyAnchors is { Count: >= 3 }
            ? NormalizeAnchors(topologyAnchors, pageWidth)
            : BuildAnchors(rows, pageWidth);
        return RenderGridRows(rows, anchors);
    }

    private static Table RenderGrid(IReadOnlyList<ReportObjectSpec> objects, int pageWidth, IReadOnlyList<int>? topologyAnchors = null)
    {
        var rows = SectionLayoutAnalyzer.GroupRows(objects);
        var anchors = topologyAnchors is { Count: >= 3 }
            ? NormalizeAnchors(topologyAnchors, pageWidth)
            : BuildAnchors(rows, pageWidth);
        return RenderGridRows(rows, anchors);
    }

    private static Table RenderGridRows(IReadOnlyList<List<ReportObjectSpec>> rows, IReadOnlyList<int> anchors)
    {
        var table = new Table();
        table.Append(new TableProperties(
            new TableWidth { Type = TableWidthUnitValues.Pct, Width = "5000" },
            new TableLayout { Type = TableLayoutValues.Fixed },
            NilTableBorders()
        ));

        var grid = new TableGrid();
        for (var i = 0; i < anchors.Count - 1; i++)
            grid.Append(new GridColumn { Width = Math.Max(1, anchors[i + 1] - anchors[i]).ToString() });
        table.Append(grid);

        foreach (var row in rows)
        {
            var tr = new TableRow();
            var rowHeight = row.Max(x => Math.Max(1, x.Bounds.Height));
            tr.Append(new TableRowProperties(new TableRowHeight {
                Val=(UInt32Value)(uint)rowHeight,
                HeightType=HeightRuleValues.AtLeast }));
            var occupied = new bool[anchors.Count - 1];

            foreach (var obj in row.OrderBy(x => x.Bounds.Left))
            {
                var start = NearestAnchor(anchors, obj.Bounds.Left);
                var end = NearestAnchor(anchors, obj.Bounds.Left + obj.Bounds.Width);
                if (end <= start) end = Math.Min(anchors.Count - 1, start + 1);
                while (start < occupied.Length && occupied[start]) start++;
                if (start >= occupied.Length) break;
                end = Math.Max(start + 1, end);
                end = Math.Min(end, anchors.Count - 1);
                var span = end - start;
                for (var c = start; c < end && c < occupied.Length; c++) occupied[c] = true;
                tr.Append(CreateGridCell(obj, span));
            }
            table.Append(tr);
        }
        return table;
    }

    private static TableCell CreateGridCell(ReportObjectSpec obj, int span)
    {
        var tcPr = new TableCellProperties();
        if (span > 1) tcPr.Append(new GridSpan { Val = span });
        ApplyCellBackground(tcPr, obj);
        ApplyCellBorders(tcPr, obj);

        var tc = new TableCell(tcPr);
        var p = BaseParagraph(obj);
        AppendObjectContent(p, obj);
        tc.Append(p);
        return tc;
    }


    private static Table RenderFramedBlock(IReadOnlyList<ReportObjectSpec> objects, int pageWidth)
    {
        var table = new Table();
        table.Append(new TableProperties(
            new TableWidth { Type = TableWidthUnitValues.Pct, Width = "5000" },
            new TableLayout { Type = TableLayoutValues.Fixed },
            new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 4 },
                new LeftBorder { Val = BorderValues.Single, Size = 4 },
                new BottomBorder { Val = BorderValues.Single, Size = 4 },
                new RightBorder { Val = BorderValues.Single, Size = 4 }
            )
        ));

        var cell = new TableCell();
        foreach (var row in SectionLayoutAnalyzer.GroupRows(objects))
            cell.Append(RenderInlineParagraph(row, pageWidth));
        table.Append(new TableRow(cell));
        return table;
    }

    private static void RenderSeparators(OpenXmlCompositeElement parent, SectionSpec section)
    {
        foreach (var line in section.Objects.Where(GeometryTopologyAnalyzer.IsLine))
        {
            // Only horizontal rules have a useful direct Word equivalent.
            if (line.Bounds.Width <= line.Bounds.Height)
                continue;

            var p = new Paragraph();
            var pp = new ParagraphProperties(
                new ParagraphBorders(
                    new BottomBorder
                    {
                        Val = BorderValues.Single,
                        Size = 4,
                        Space = 1,
                        Color = "000000"
                    }),
                new SpacingBetweenLines { Before = "0", After = "0" });
            p.Append(pp);
            parent.Append(p);
        }
    }


    // Unlike generic grid anchors, table boundaries are already absolute Crystal edges.
    // Do not synthesize page edges (0/pageWidth): doing so invents phantom cells.
    private static List<int> NormalizeTableBoundaries(IReadOnlyList<int> anchors, int pageWidth)
    {
        return anchors
            .Select(x => Math.Max(0, Math.Min(pageWidth, x)))
            .Distinct()
            .OrderBy(x => x)
            .ToList();
    }

    private static List<int> NormalizeAnchors(IReadOnlyList<int> anchors, int pageWidth)
    {
        var result = anchors
            .Select(x => Math.Max(0, Math.Min(pageWidth, x)))
            .Distinct()
            .OrderBy(x => x)
            .ToList();
        if (result.Count == 0 || result[0] != 0) result.Insert(0, 0);
        if (result[^1] != pageWidth) result.Add(pageWidth);
        return result;
    }

    private static List<int> BuildAnchors(IReadOnlyList<List<ReportObjectSpec>> rows, int pageWidth)
    {
        const int tolerance = 120;
        var raw = new List<int> { 0, Math.Max(1, pageWidth) };
        foreach (var obj in rows.SelectMany(x => x))
        {
            raw.Add(Math.Max(0, obj.Bounds.Left));
            raw.Add(Math.Min(Math.Max(1, pageWidth), obj.Bounds.Left + obj.Bounds.Width));
        }

        raw.Sort();
        var anchors = new List<int>();
        foreach (var x in raw)
        {
            if (anchors.Count == 0 || Math.Abs(anchors[^1] - x) > tolerance)
                anchors.Add(x);
            else
                anchors[^1] = (anchors[^1] + x) / 2;
        }

        if (anchors[0] != 0) anchors.Insert(0, 0);
        if (anchors[^1] != pageWidth) anchors.Add(pageWidth);
        return anchors;
    }

    private static int NearestAnchor(IReadOnlyList<int> anchors, int value)
    {
        var best = 0;
        var delta = int.MaxValue;
        for (var i = 0; i < anchors.Count; i++)
        {
            var d = Math.Abs(anchors[i] - value);
            if (d < delta) { delta = d; best = i; }
        }
        return best;
    }

    private static Paragraph BaseParagraph(ReportObjectSpec obj)
    {
        var p = new Paragraph();
        var pp = new ParagraphProperties(
            new SpacingBetweenLines { Before = "0", After = "0" }
        );

        var justification = ToJustification(obj.Style?.HorizontalAlignment);
        if (justification is not null) pp.Append(justification);

        if (obj.Behavior?.KeepTogether == true)
            pp.Append(new KeepNext());

        p.Append(pp);
        return p;
    }

    private static void AppendObjectContent(Paragraph p, ReportObjectSpec obj)
    {
        var text = obj.Include is not null
            ? IncludeText(obj)
            : obj.Type == "FieldObject"
                ? JinjaExpressionMapper.FromBinding(obj.Binding)
                : JinjaExpressionMapper.FromText(obj.Text);

        AppendTextRun(p, text, obj);
    }

    private static string IncludeText(ReportObjectSpec obj) =>
        obj.Include?.Jinja ?? $@"{{% include ""{obj.Include?.Template}"" %}}";

    private static void AppendTextRun(Paragraph paragraph, string text, ReportObjectSpec obj)
    {
        var run = new Run();
        var rp = new RunProperties();
        var font = obj.Style?.Font;

        if (font is not null)
        {
            if (!string.IsNullOrWhiteSpace(font.Family))
                rp.Append(new RunFonts { Ascii = font.Family, HighAnsi = font.Family, EastAsia = font.Family });

            if (font.SizePt > 0)
            {
                var hp = Math.Max(1, (int)Math.Round(font.SizePt * 2));
                rp.Append(new FontSize { Val = hp.ToString() });
                rp.Append(new FontSizeComplexScript { Val = hp.ToString() });
            }

            if (font.Bold) rp.Append(new Bold());
            if (font.Italic) rp.Append(new Italic());
            if (font.Underline) rp.Append(new Underline { Val = UnderlineValues.Single });
            if (font.Strikeout) rp.Append(new Strike());
        }

        var color = NormalizeHex(obj.Style?.Foreground?.Hex);
        if (color is not null) rp.Append(new Color { Val = color });

        run.Append(rp);
        run.Append(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
        paragraph.Append(run);
    }

    private static void AttachHeader(MainDocumentPart main, SectionProperties sectPr,
        IReadOnlyList<SectionSpec> sections, PageSpec page, LayoutPlan plan)
    {
        var part = main.AddNewPart<HeaderPart>();
        part.Header = new Header();
        var builder = new DocxTemplateBuilder();
        foreach (var section in sections)
            builder.RenderSection(part.Header, section, page, plan);
        part.Header.Save();

        sectPr.Append(new HeaderReference
        {
            Type = HeaderFooterValues.Default,
            Id = main.GetIdOfPart(part)
        });
    }

    private static void AttachFooter(MainDocumentPart main, SectionProperties sectPr,
        IReadOnlyList<SectionSpec> sections, PageSpec page, LayoutPlan plan)
    {
        var part = main.AddNewPart<FooterPart>();
        part.Footer = new Footer();
        var builder = new DocxTemplateBuilder();
        foreach (var section in sections)
            builder.RenderSection(part.Footer, section, page, plan);
        part.Footer.Save();

        sectPr.Append(new FooterReference
        {
            Type = HeaderFooterValues.Default,
            Id = main.GetIdOfPart(part)
        });
    }

    private static bool IsPageHeader(SectionSpec s) =>
        s.Kind.Contains("PageHeader", StringComparison.OrdinalIgnoreCase);

    private static bool IsPageFooter(SectionSpec s) =>
        s.Kind.Contains("PageFooter", StringComparison.OrdinalIgnoreCase);

    private static TableBorders NilTableBorders() => new(
        new TopBorder { Val = BorderValues.Nil },
        new LeftBorder { Val = BorderValues.Nil },
        new BottomBorder { Val = BorderValues.Nil },
        new RightBorder { Val = BorderValues.Nil },
        new InsideHorizontalBorder { Val = BorderValues.Nil },
        new InsideVerticalBorder { Val = BorderValues.Nil });

    private static TableCellBorders NilCellBorders() => new(
        new TopBorder { Val = BorderValues.Nil },
        new LeftBorder { Val = BorderValues.Nil },
        new BottomBorder { Val = BorderValues.Nil },
        new RightBorder { Val = BorderValues.Nil });

    private static void ApplyCellBackground(TableCellProperties props, ReportObjectSpec obj)
    {
        var hex = NormalizeHex(obj.Style?.Border?.Background?.Hex);
        if (hex is not null && hex != "FFFFFF")
            props.Append(new Shading { Val = ShadingPatternValues.Clear, Fill = hex });
    }

    private static void ApplyCellBorders(TableCellProperties props, ReportObjectSpec obj)
    {
        var b = obj.Style?.Border;
        if (b is null) return;
        var color = NormalizeHex(b.Color?.Hex) ?? "000000";
        props.Append(new TableCellBorders(
            new TopBorder { Val = ToBorder(b.Top), Color = color, Size = 4 },
            new LeftBorder { Val = ToBorder(b.Left), Color = color, Size = 4 },
            new BottomBorder { Val = ToBorder(b.Bottom), Color = color, Size = 4 },
            new RightBorder { Val = ToBorder(b.Right), Color = color, Size = 4 }
        ));
    }

    private static EnumValue<BorderValues> ToBorder(string? style)
    {
        if (string.IsNullOrWhiteSpace(style) || style.Equals("NoLine", StringComparison.OrdinalIgnoreCase))
            return BorderValues.Nil;
        if (style.Contains("Double", StringComparison.OrdinalIgnoreCase)) return BorderValues.Double;
        if (style.Contains("Dash", StringComparison.OrdinalIgnoreCase)) return BorderValues.Dashed;
        if (style.Contains("Dot", StringComparison.OrdinalIgnoreCase)) return BorderValues.Dotted;
        return BorderValues.Single;
    }

    private static Justification? ToJustification(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return null;
        if (value.Contains("Center", StringComparison.OrdinalIgnoreCase))
            return new Justification { Val = JustificationValues.Center };
        if (value.Contains("Right", StringComparison.OrdinalIgnoreCase))
            return new Justification { Val = JustificationValues.Right };
        if (value.Contains("Justified", StringComparison.OrdinalIgnoreCase))
            return new Justification { Val = JustificationValues.Both };
        if (value.Contains("Left", StringComparison.OrdinalIgnoreCase))
            return new Justification { Val = JustificationValues.Left };
        return null;
    }

    private static Paragraph PageBreakParagraph() =>
        new(new Run(new Break { Type = BreakValues.Page }));

    private static SectionProperties BuildSectionProperties(PageSpec page)
    {
        var landscape = string.Equals(page.Orientation, "Landscape", StringComparison.OrdinalIgnoreCase);
        uint width = 11906, height = 16838;
        if (landscape) (width, height) = (height, width);

        return new SectionProperties(
            new PageSize
            {
                Width = width,
                Height = height,
                Orient = landscape ? PageOrientationValues.Landscape : PageOrientationValues.Portrait
            },
            new PageMargin
            {
                Top = 360, Bottom = 360, Left = 360, Right = 360,
                Header = 0, Footer = 0, Gutter = 0
            });
    }

    private static string? NormalizeHex(string? value) =>
        string.IsNullOrWhiteSpace(value) ? null : value.Trim().TrimStart('#').ToUpperInvariant();

    private static void AddStyles(MainDocumentPart main)
    {
        var styles = main.AddNewPart<StyleDefinitionsPart>();
        styles.Styles = new Styles(
            new Style(
                new StyleName { Val = "Normal" },
                new StyleRunProperties(
                    new RunFonts { Ascii = "Arial", HighAnsi = "Arial" },
                    new FontSize { Val = "18" }
                ))
            {
                Type = StyleValues.Paragraph,
                StyleId = "Normal",
                Default = true
            });
        styles.Styles.Save();
    }
}
