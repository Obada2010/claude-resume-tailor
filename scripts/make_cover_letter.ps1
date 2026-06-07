<#
  Builds a clean, professional cover letter (.docx + .pdf) from a JSON spec, in a
  style that pairs with the resume. Keep all content TRUTHFUL and grounded in the resume.
    Usage: pwsh make_cover_letter.ps1 -SpecPath "<cover_spec.json>"
  Spec fields:
    name, contact            (header; contact is one line e.g. "City | phone | email")
    date                     (e.g. "June 8, 2026")
    recipient   (optional)   (array of lines, e.g. ["Talent Acquisition Product","JPMorganChase"])
    salutation               (e.g. "Dear Hiring Team,")
    paragraphs               (array of body paragraphs)
    closing     (optional)   (default "Sincerely,")
    output                   (.docx path; PDF written alongside)
    font        (optional)   (default "Calibri")
#>
param([Parameter(Mandatory=$true)][string]$SpecPath)
$ErrorActionPreference = 'Stop'
if (-not (Test-Path -LiteralPath $SpecPath)) { throw "Spec not found: $SpecPath" }
$spec = Get-Content -Raw -LiteralPath $SpecPath | ConvertFrom-Json

$font   = if ($spec.font) { $spec.font } else { 'Calibri' }
$close  = if ($spec.closing) { $spec.closing } else { 'Sincerely,' }
$output = $spec.output
if ([string]::IsNullOrWhiteSpace($output)) { throw "spec.output is required" }
if (-not [System.IO.Path]::IsPathRooted($output)) { $output = Join-Path (Get-Location).Path $output }
$output = [System.IO.Path]::GetFullPath($output)   # normalize / -> \ (resolve relative to PowerShell's $PWD)
$outDir = Split-Path -Parent $output
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $null
try {
  $doc = $word.Documents.Add()
  $sel = $word.Selection

  function Add-Line($txt, $size, $bold, $align, $spaceAfter) {
    $sel.Font.Name = $font; $sel.Font.Size = [single]$size; $sel.Font.Bold = [bool]$bold
    $sel.ParagraphFormat.Alignment = [int]$align          # 0 left, 1 center, 3 justify
    $sel.ParagraphFormat.SpaceAfter = [single]$spaceAfter
    $sel.TypeText($txt)
    $sel.TypeParagraph()
  }

  Add-Line $spec.name    18 $true  1 0     # name, centered, bold
  Add-Line $spec.contact 10 $false 1 10    # contact, centered
  Add-Line $spec.date    11 $false 0 10    # date, left

  if ($spec.recipient) {
    foreach ($r in $spec.recipient) { Add-Line $r 11 $false 0 0 }
    $sel.TypeParagraph()
  }

  Add-Line $spec.salutation 11 $false 0 10
  foreach ($p in $spec.paragraphs) { Add-Line $p 11 $false 0 10 }
  Add-Line $close 11 $false 0 0
  Add-Line $spec.name 11 $false 0 0

  $doc.SaveAs2($output, 16)   # 16 = wdFormatDocumentDefault (.docx)
  $pdf = [System.IO.Path]::ChangeExtension($output, '.pdf')
  $doc.ExportAsFixedFormat($pdf, 17)
  $pages = $doc.ComputeStatistics(2)
  Write-Output ("PAGES=" + $pages)
  Write-Output ("DOCX=" + $output)
  Write-Output ("PDF=" + $pdf)
}
finally {
  if ($doc) { try { $doc.Close($false) } catch {} }
  $word.Quit()
}
