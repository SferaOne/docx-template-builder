using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using CrystalDecisions.CrystalReports.Engine;

namespace CrystalSubreportExtractor;

internal static class Program
{
    private static int Main(string[] args)
    {
        if (args.Length < 1 || args.Contains("--help")) { Usage(); return 2; }
        var input = Path.GetFullPath(args[0]);
        var output = GetOption(args, "-o", "--output") ?? Path.Combine(Path.GetDirectoryName(input)!, Path.GetFileNameWithoutExtension(input)+".subreports");
        output = Path.GetFullPath(output); Directory.CreateDirectory(output);
        try {
            var items = new SubreportExtractor().Extract(input, output, args.Contains("--recursive"), args.Contains("--overwrite"));
            Console.WriteLine($"Extracted: {items.Count}");
            foreach (var x in items) Console.WriteLine($"  {x.LogicalPath} -> {x.OutputFile}");
            return 0;
        } catch(Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }
    private static string? GetOption(string[] args, params string[] names) { for(int i=0;i<args.Length-1;i++) if(names.Contains(args[i],StringComparer.OrdinalIgnoreCase)) return args[i+1]; return null; }
    private static void Usage() => Console.WriteLine("CrystalSubreportExtractor report.rpt -o extracted [--recursive] [--overwrite]");
}

public sealed class ExtractedSubreport { public string LogicalPath {get;init;}=""; public string CrystalName {get;init;}=""; public string OutputFile {get;init;}=""; }

public sealed class SubreportExtractor
{
    public IReadOnlyList<ExtractedSubreport> Extract(string reportPath,string outputDirectory,bool recursive,bool overwrite)
    {
        using var report=new ReportDocument(); report.Load(reportPath,OpenReportMethod.OpenReportByTempCopy);
        var result=new List<ExtractedSubreport>();
        ExtractFromDocument(report,Path.GetFileNameWithoutExtension(reportPath),outputDirectory,recursive,overwrite,result,new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        WriteManifest(outputDirectory,reportPath,result); return result;
    }
    private static void ExtractFromDocument(ReportDocument owner,string parent,string output,bool recursive,bool overwrite,List<ExtractedSubreport> result,HashSet<string> visited)
    {
        foreach(ReportDocument sub in owner.Subreports) {
            var name=sub.Name; var logical=parent+"/"+name; if(!visited.Add(logical)) continue;
            var file=Path.Combine(output,Sanitize(logical.Replace("/","__"))+".rpt");
            if(File.Exists(file)&&!overwrite) throw new IOException($"Output already exists: {file}. Use --overwrite.");
            sub.SaveAs(file,ReportFileFormat.V11);
            result.Add(new ExtractedSubreport{LogicalPath=logical,CrystalName=name,OutputFile=file});
            if(recursive) ExtractFromDocument(sub,logical,output,recursive,overwrite,result,visited);
        }
    }
    private static string Sanitize(string s) { foreach(var c in Path.GetInvalidFileNameChars()) s=s.Replace(c,'_'); return s.Trim().TrimEnd('.'); }
    private static void WriteManifest(string dir,string source,IEnumerable<ExtractedSubreport> items) { using var w=new StreamWriter(Path.Combine(dir,"subreports.yaml")); w.WriteLine($"source: {Y(source)}"); w.WriteLine("subreports:"); foreach(var x in items){w.WriteLine($"  - logicalPath: {Y(x.LogicalPath)}");w.WriteLine($"    crystalName: {Y(x.CrystalName)}");w.WriteLine($"    rpt: {Y(Path.GetFileName(x.OutputFile))}");} }
    private static string Y(string s)=>"\""+s.Replace("\\","\\\\").Replace("\"","\\\"")+"\"";
}
