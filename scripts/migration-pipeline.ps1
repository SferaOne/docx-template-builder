param([Parameter(Mandatory=$true)][string]$Report,[Parameter(Mandatory=$true)][string]$WorkDir,[string]$SubreportExtractor=".\tools\CrystalSubreportExtractor\bin\Release\net48\CrystalSubreportExtractor.exe")
$ErrorActionPreference="Stop"
$rptDir=Join-Path $WorkDir "rpt"; $yamlDir=Join-Path $WorkDir "yaml"; $docxDir=Join-Path $WorkDir "docx"
New-Item -ItemType Directory -Force $rptDir,$yamlDir,$docxDir|Out-Null
Copy-Item $Report (Join-Path $rptDir ([IO.Path]::GetFileName($Report))) -Force
& $SubreportExtractor $Report -o $rptDir --recursive --overwrite
Write-Host "Stage 1 complete: $rptDir"
Write-Host "Stage 2: run the existing RPT -> YAML extractor for every RPT."
Write-Host "Stage 3: run DocxTemplateBuilder for every YAML."
