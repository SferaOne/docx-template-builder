using DocxTemplateBuilder.Core.Layout;
using DocxTemplateBuilder.Core.Parsing;
using Builder = DocxTemplateBuilder.Docx.DocxTemplateBuilder;

if (args.Length < 3 || !args[0].Equals("build", StringComparison.OrdinalIgnoreCase))
{
    PrintUsage();
    return 2;
}

var yamlPath = args[1];
string? outputPath = null;
string? planPath = null;
string? irPath = null;

for (var i = 2; i < args.Length; i++)
{
    if (args[i] is "-o" or "--output")
        outputPath = i + 1 < args.Length ? args[++i] : null;
    else if (args[i] == "--plan")
        planPath = i + 1 < args.Length ? args[++i] : null;
    else if (args[i] == "--ir")
        irPath = i + 1 < args.Length ? args[++i] : null;
}

if (outputPath is null)
{
    Console.Error.WriteLine("Missing -o/--output.");
    return 2;
}

try
{
    var report = YamlReportReader.Read(yamlPath);
    var result = new Builder().Build(report, outputPath);
    var plan = result.Plan;

    if (planPath is not null)
    {
        LayoutPlanWriter.Write(plan, planPath);
        Console.WriteLine($"Layout plan: {Path.GetFullPath(planPath)}");
    }

    if (irPath is not null)
    {
        DocumentLayoutIrWriter.Write(result.Ir, irPath);
        Console.WriteLine($"Document IR: {Path.GetFullPath(irPath)}");
    }

    Console.WriteLine($"DOCX template: {Path.GetFullPath(outputPath)}");
    return 0;
}
catch (Exception ex)
{
    Console.Error.WriteLine(ex);
    return 1;
}

static void PrintUsage()
{
    Console.WriteLine("""
DocxTemplateBuilder v0.2

Usage:
  DocxTemplateBuilder.Cli build report.spec.yaml -o template.docx [--plan layout-plan.yaml] [--ir document-ir.yaml]

Changes in v0.2:
  * tables are no longer the default layout primitive;
  * one visual baseline -> paragraph + runs/tab stops;
  * one subreport -> include paragraph;
  * repeated multi-row anchors -> Word table;
  * complex layout -> table fallback;
  * PageHeader/PageFooter -> real Word header/footer;
  * suppress=true is preserved until conditional suppression formulas are available;
  * optional diagnostic layout plan.
""");
}
