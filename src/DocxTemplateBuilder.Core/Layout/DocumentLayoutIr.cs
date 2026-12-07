namespace DocxTemplateBuilder.Core.Layout;

public enum TableSemanticType
{
    None,
    AlignmentTable,
    LogicalTable,
    FormTable,
    PhysicalTable
}

public enum DocumentBlockKind
{
    Empty,
    Paragraph,
    Include,
    Separator,
    FramedBlock,
    Table
}

public sealed class DocumentLayoutIr
{
    public List<DocumentBlock> Header { get; set; } = new();
    public List<DocumentBlock> Body { get; set; } = new();
    public List<DocumentBlock> Footer { get; set; } = new();
    public List<string> Warnings { get; set; } = new();
}

public sealed class DocumentBlock
{
    public DocumentBlockKind Kind { get; set; }
    public TableSemanticType TableType { get; set; } = TableSemanticType.None;
    public List<string> Sections { get; set; } = new();
    public List<string> ObjectNames { get; set; } = new();
    public List<int> XAnchors { get; set; } = new();
    public double Confidence { get; set; }
    public List<string> Evidence { get; set; } = new();
    public string? PhysicalRegionId { get; set; }
    public int? PhysicalRegionTop { get; set; }
    public int? PhysicalRegionBottom { get; set; }
    public string? PhysicalRegionSource { get; set; }
}
