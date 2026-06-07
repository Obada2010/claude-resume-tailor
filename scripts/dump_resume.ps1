<#
  Dumps every non-empty paragraph of a .docx with its index and a bold flag.
  Use this to read exact resume wording so you can craft unique `find` substrings,
  and to spot paragraphs with inline bold that must be preserved.
    Usage: pwsh dump_resume.ps1 -Path "C:/path/to/resume.docx"
#>
param([Parameter(Mandatory=$true)][string]$Path)
$ErrorActionPreference = 'Stop'
if (-not (Test-Path -LiteralPath $Path)) { throw "Not found: $Path" }

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $null
try {
  $doc = $word.Documents.Open((Resolve-Path -LiteralPath $Path).Path, $false, $true)
  $i = 0
  foreach ($p in $doc.Paragraphs) {
    $i++
    $t = ($p.Range.Text -replace "[\r\n\x07\x0b\x0c]", " ").Trim()
    if ($t.Length -eq 0) { continue }
    $b = $p.Range.Font.Bold
    $flag = if ($b -eq 9999999) { "~bold " } elseif ($b -eq -1) { "BOLD  " } else { "      " }
    "{0,3}  {1}{2}" -f $i, $flag, $t
  }
}
finally {
  if ($doc) { $doc.Close($false) }
  $word.Quit()
}
