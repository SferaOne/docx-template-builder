using YamlDotNet.Serialization;
using YamlDotNet.Serialization.NamingConventions;

namespace DocxTemplateBuilder.Core.Layout;

public static class DocumentLayoutIrWriter
{
    public static void Write(DocumentLayoutIr ir, string path)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);
        var serializer = new SerializerBuilder()
            .WithNamingConvention(CamelCaseNamingConvention.Instance).Build();
        File.WriteAllText(path, serializer.Serialize(ir));
    }
}
