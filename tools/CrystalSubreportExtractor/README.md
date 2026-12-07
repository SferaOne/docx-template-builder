# CrystalSubreportExtractor

Stage 1: extracts embedded Crystal subreports into standalone `.rpt` files.

Targets **.NET Framework 4.8 / Windows** because it uses the installed Crystal Reports XI R2 SP6 runtime. Keep `PlatformTarget=x86` for a 32-bit runtime.

Build:
```powershell
dotnet build -p:CrystalAssembliesDir="C:\Program Files (x86)\Business Objects\Common\3.5\managed"
```

Run:
```powershell
CrystalSubreportExtractor.exe policy.rpt -o .\work\rpt --recursive --overwrite
```

It uses `ReportDocument.Subreports` and `SaveAs(..., ReportFileFormat.V11)` and writes `subreports.yaml`. Recursive names include the parent chain to avoid filename collisions.
