namespace DocxTemplateBuilder.Core.Layout;

public enum LayoutStrategy
{
    Empty,
    Paragraph,
    Include,
    Grid,
    FramedBlock,
    FlowWithSeparators,
    FallbackGrid
}

public sealed class LayoutPlan
{
    public List<SectionLayoutPlan> Sections { get; set; } = new();
    public List<string> Warnings { get; set; } = new();
}

public sealed class SectionLayoutPlan
{
    public string Name { get; set; } = "";
    public string Kind { get; set; } = "";
    public LayoutStrategy Strategy { get; set; }
    public string GeometryRole { get; set; } = "None";
    public double Confidence { get; set; }
    public List<int> XAnchors { get; set; } = new();
    public List<int> YAnchors { get; set; } = new();
    public List<string> Evidence { get; set; } = new();
    // Stable identity of a document-level physical geometry region. Sections may only
    // be merged into one PhysicalTable when this id is equal.
    public string? PhysicalRegionId { get; set; }
    public int? PhysicalRegionTop { get; set; }
    public int? PhysicalRegionBottom { get; set; }
    public string? PhysicalRegionSource { get; set; }
    public List<LayoutRowPlan> Rows { get; set; } = new();
    public List<string> ObjectNames { get; set; } = new();
    public List<string> DecorationObjects { get; set; } = new();
    public List<string> Warnings { get; set; } = new();
}

public sealed class LayoutRowPlan
{
    public int Top { get; set; }
    public int Bottom { get; set; }
    public List<string> ObjectNames { get; set; } = new();
}
