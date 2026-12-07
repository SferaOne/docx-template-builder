namespace DocxTemplateBuilder.Core.Model;

public sealed class ReportSpec
{
    public string? SchemaVersion { get; set; }
    public SourceSpec? Source { get; set; }
    public PageSpec Page { get; set; } = new();
    public List<SectionSpec> Sections { get; set; } = new();
    public DataDefinitionSpec? DataDefinition { get; set; }
}

public sealed class SourceSpec
{
    public string? File { get; set; }
    public string? Name { get; set; }
}

public sealed class PageSpec
{
    public string? PaperSize { get; set; }
    public string? Orientation { get; set; }
    public int ContentWidth { get; set; }
    public int ContentHeight { get; set; }
    public int MarginLeft { get; set; }
    public int MarginRight { get; set; }
    public int MarginTop { get; set; }
    public int MarginBottom { get; set; }
}

public sealed class SectionSpec
{
    public string Name { get; set; } = "";
    public string Kind { get; set; } = "";
    public int Height { get; set; }
    public SectionBehaviorSpec Behavior { get; set; } = new();
    public ColorSpec? Background { get; set; }
    public List<ReportObjectSpec> Objects { get; set; } = new();
}

public sealed class SectionBehaviorSpec
{
    public bool KeepTogether { get; set; }
    public bool NewPageAfter { get; set; }
    public bool NewPageBefore { get; set; }
    public bool PrintAtBottomOfPage { get; set; }
    public bool ResetPageNumberAfter { get; set; }
    public bool Suppress { get; set; }
    public bool SuppressIfBlank { get; set; }
    public bool UnderlaySection { get; set; }
}

public sealed class ReportObjectSpec
{
    public string Name { get; set; } = "";
    public string Type { get; set; } = "";
    public BoundsSpec Bounds { get; set; } = new();
    public BindingSpec? Binding { get; set; }
    public string? Text { get; set; }
    public StyleSpec? Style { get; set; }
    public ObjectBehaviorSpec? Behavior { get; set; }
    public ValueFormatSpec? ValueFormat { get; set; }
    public IncludeSpec? Include { get; set; }
}

public sealed class BoundsSpec
{
    public int Left { get; set; }
    public int Top { get; set; }
    public int Width { get; set; }
    public int Height { get; set; }
}

public sealed class BindingSpec
{
    public string? Kind { get; set; }
    public string? Name { get; set; }
}

public sealed class StyleSpec
{
    public FontSpec? Font { get; set; }
    public ColorSpec? Foreground { get; set; }
    public BorderSpec? Border { get; set; }
    public string? HorizontalAlignment { get; set; }
}

public sealed class FontSpec
{
    public string? Family { get; set; }
    public double SizePt { get; set; }
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public bool Underline { get; set; }
    public bool Strikeout { get; set; }
}

public sealed class ColorSpec
{
    public string? Hex { get; set; }
    public int Argb { get; set; }
}

public sealed class BorderSpec
{
    public ColorSpec? Background { get; set; }
    public ColorSpec? Color { get; set; }
    public string? Top { get; set; }
    public string? Bottom { get; set; }
    public string? Left { get; set; }
    public string? Right { get; set; }
    public bool DropShadow { get; set; }
}

public sealed class ObjectBehaviorSpec
{
    public bool CanGrow { get; set; }
    public bool CloseAtPageBreak { get; set; }
    public bool KeepTogether { get; set; }
    public bool Suppress { get; set; }
}

public sealed class IncludeSpec
{
    public string? CrystalSubreportName { get; set; }
    public string? Template { get; set; }
    public string? Jinja { get; set; }
}

public sealed class ValueFormatSpec
{
    public Dictionary<string, object?>? Boolean { get; set; }
    public Dictionary<string, object?>? Common { get; set; }
    public Dictionary<string, object?>? Date { get; set; }
    public Dictionary<string, object?>? DateTime { get; set; }
    public Dictionary<string, object?>? Numeric { get; set; }
    public Dictionary<string, object?>? Time { get; set; }
}

public sealed class DataDefinitionSpec
{
    public List<Dictionary<string, object?>>? Formulas { get; set; }
    public List<Dictionary<string, object?>>? Parameters { get; set; }
    public List<Dictionary<string, object?>>? Groups { get; set; }
    public List<Dictionary<string, object?>>? Sorts { get; set; }
}
