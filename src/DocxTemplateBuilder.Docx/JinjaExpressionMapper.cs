using System.Text.RegularExpressions;
using DocxTemplateBuilder.Core.Model;

namespace DocxTemplateBuilder.Docx;

public static partial class JinjaExpressionMapper
{
    [GeneratedRegex(@"\{(@?[^{}]+)\}")]
    private static partial Regex CrystalTokenRegex();

    public static string FromText(string? text)
    {
        if (string.IsNullOrEmpty(text))
            return string.Empty;

        return CrystalTokenRegex().Replace(text, match =>
        {
            var token = match.Groups[1].Value.Trim();
            return "{{ " + Normalize(token) + " }}";
        });
    }

    public static string FromBinding(BindingSpec? binding)
    {
        if (binding?.Name is null)
            return string.Empty;

        var raw = binding.Name.Trim();

        if (raw.StartsWith("{") && raw.EndsWith("}"))
            raw = raw[1..^1];

        return "{{ " + Normalize(raw) + " }}";
    }

    private static string Normalize(string token)
    {
        // v0.1 intentionally preserves Crystal naming.
        // {@Formula} -> {{ @Formula }}
        // {TABLE.FIELD} -> {{ TABLE.FIELD }}
        return token.Trim();
    }
}
