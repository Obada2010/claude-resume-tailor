<#
  Builds a JD-tailored copy of a master resume from a JSON spec, preserving the
  master's formatting, and exports a PDF. See SKILL.md for the spec schema and
  reference/example-spec.json for an example.
    Usage: pwsh tailor_resume.ps1 -SpecPath "C:/path/to/_resume_spec.json"
  Prints: PAGES=<n>, any UNMATCHED find-strings, and the DOCX/PDF paths.
#>
param([Parameter(Mandatory=$true)][string]$SpecPath)
$ErrorActionPreference = 'Stop'

if (-not (Test-Path -LiteralPath $SpecPath)) { throw "Spec not found: $SpecPath" }
$spec = Get-Content -Raw -LiteralPath $SpecPath | ConvertFrom-Json

$master = $spec.master
$output = $spec.output
if ([string]::IsNullOrWhiteSpace($master)) { throw "spec.master is required" }
if ([string]::IsNullOrWhiteSpace($output)) { throw "spec.output is required" }
if (-not (Test-Path -LiteralPath $master)) { throw "Master resume not found: $master" }

$outDir = Split-Path -Parent $output
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
  New-Item -ItemType Directory -Force -Path $outDir | Out-Null
}
Copy-Item -LiteralPath $master -Destination $output -Force
$output = (Resolve-Path -LiteralPath $output).Path

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $null
$missing = @()
try {
  $doc = $word.Documents.Open($output, $false, $false)

  function Set-ParaText($para, $newText) {
    $r = $para.Range; $r.End = $r.End - 1; $r.Text = $newText
  }
  function Find-Para($needle) {
    foreach ($p in $doc.Paragraphs) {
      if ($p.Range.Text.Contains($needle)) { return $p }
    }
    return $null
  }
  function Set-BoldWords($para, $words) {
    foreach ($w in $words) {
      $fr = $para.Range.Duplicate
      $f = $fr.Find; $f.ClearFormatting(); $f.Forward = $true; $f.Wrap = 0  # wdFindStop
      if ($f.Execute($w)) { $fr.Font.Bold = $true }
    }
  }

  # --- 1) Paragraph replacements -------------------------------------------------
  if ($spec.replacements) {
    foreach ($rep in $spec.replacements) {
      $p = Find-Para $rep.find
      if ($null -eq $p) { $missing += "replacement: $($rep.find)"; continue }
      Set-ParaText $p $rep.text
      $p.Range.Font.Bold = $false
      if ($rep.bold) { Set-BoldWords $p $rep.bold }
    }
  }

  # --- 2) Skills (replace only text after the colon; keep bold label) ------------
  if ($spec.skills) {
    foreach ($sk in $spec.skills) {
      $p = Find-Para $sk.label
      if ($null -eq $p) { $missing += "skill: $($sk.label)"; continue }
      $txt = $p.Range.Text
      $colon = $txt.IndexOf(':')
      if ($colon -lt 0) { $missing += "skill(no colon): $($sk.label)"; continue }
      $start = $p.Range.Start + $colon + 1
      $end = $p.Range.End - 1
      $sub = $doc.Range($start, $end)
      $sub.Text = $sk.text
      $sub.Font.Bold = $false
    }
  }

  # --- 3) Summary section (header w/ bottom-border rule + body) ------------------
  if (-not [string]::IsNullOrWhiteSpace($spec.summary)) {
    $beforeNeedle = if ($spec.summaryInsertBefore) { $spec.summaryInsertBefore } else { 'EDUCATION' }
    $hdrText = if ($spec.summaryHeader) { $spec.summaryHeader } else { 'SUMMARY' }
    $anchorP = Find-Para $beforeNeedle
    if ($null -eq $anchorP) {
      $missing += "summaryInsertBefore: $beforeNeedle"
    } else {
      $hName = $anchorP.Range.Font.Name        # match the section-header font
      $hSize = $anchorP.Range.Font.Size
      $insStart = $anchorP.Range.Start
      $ins = $doc.Range($insStart, $insStart)
      $ins.InsertBefore($hdrText + "`r" + $spec.summary + "`r")

      $hp = Find-Para $hdrText
      $hf = $hp.Range.Font
      $hf.Name = $hName; if ($hSize -gt 0) { $hf.Size = $hSize }
      $hf.Bold = $true; $hf.Italic = $false; $hf.Underline = 0; $hf.Color = -16777216
      $hp.LeftIndent = 0; $hp.FirstLineIndent = 0; $hp.Alignment = 0
      try { $hp.Range.ListFormat.RemoveNumbers() } catch {}
      $bb = $hp.Borders.Item(-3)               # wdBorderBottom = the divider rule
      $bb.LineStyle = 1; $bb.LineWidth = 6; $bb.Color = -16777216

      $bodyP = $hp.Next()
      $bf = $bodyP.Range.Font
      $bf.Name = $hName; $bf.Size = 10; $bf.Bold = $false; $bf.Italic = $false
      $bf.Underline = 0; $bf.Color = -16777216
      $bodyP.LeftIndent = 0; $bodyP.FirstLineIndent = 0; $bodyP.Alignment = 0
      try { $bodyP.Range.ListFormat.RemoveNumbers() } catch {}
      $bodyP.Borders.Item(-3).LineStyle = 0
    }
  }

  # --- 4) Auto-fit to one page (shrink empty spacer paragraphs) ------------------
  $autofit = $true
  if ($spec.PSObject.Properties.Name -contains 'autofit') { $autofit = [bool]$spec.autofit }
  if ($autofit) {
    $anchorStarts = @{}
    foreach ($s in $doc.Shapes) {
      try { $anchorStarts[[int]$s.Anchor.Paragraphs.Item(1).Range.Start] = $true } catch {}
    }
    foreach ($p in $doc.Paragraphs) {
      if ($p.Range.Text.Trim().Length -eq 0 -and -not $anchorStarts.ContainsKey([int]$p.Range.Start)) {
        if ($p.Range.Font.Size -gt 6) { $p.Range.Font.Size = 6 }
      }
    }
    $doc.Repaginate()
    $iter = 0
    while ($doc.ComputeStatistics(2) -gt 1 -and $iter -lt 8) {
      $iter++
      foreach ($p in $doc.Paragraphs) {
        if ($p.Range.Text.Trim().Length -eq 0 -and -not $anchorStarts.ContainsKey([int]$p.Range.Start)) {
          $sz = $p.Range.Font.Size
          if ($sz -gt 3) { $p.Range.Font.Size = [Math]::Max(3, $sz - 1) }
        }
      }
      $doc.Repaginate()
    }
  }

  # --- 5) Save + export PDF ------------------------------------------------------
  $doc.Save()
  $pdf = [System.IO.Path]::ChangeExtension($output, '.pdf')
  $doc.ExportAsFixedFormat($pdf, 17)   # 17 = wdExportFormatPDF
  $pages = $doc.ComputeStatistics(2)

  Write-Output ("PAGES=" + $pages)
  if ($missing.Count -gt 0) {
    Write-Output "UNMATCHED (fix these 'find'/'label' strings — must uniquely match one paragraph):"
    $missing | ForEach-Object { Write-Output ("  - " + $_) }
  } else {
    Write-Output "All replacements matched."
  }
  Write-Output ("DOCX=" + $output)
  Write-Output ("PDF=" + $pdf)
}
finally {
  if ($doc) { try { $doc.Close($false) } catch {} }
  $word.Quit()
}
