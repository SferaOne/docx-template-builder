using DocxTemplateBuilder.Core.Model;
using YamlDotNet.Serialization;
using YamlDotNet.Serialization.NamingConventions;

namespace DocxTemplateBuilder.Core.Parsing;

public static class YamlReportReader
{
    public static ReportSpec Read(string path)
    {
        var yaml = File.ReadAllText(path);
        var deserializer = new DeserializerBuilder()
            .WithNamingConvention(CamelCaseNamingConvention.Instance)
            .IgnoreUnmatchedProperties()
            .Build();

        return deserializer.Deserialize<ReportSpec>(yaml)
               ?? throw new InvalidDataException("YAML does not contain a report specification.");
    }
}
