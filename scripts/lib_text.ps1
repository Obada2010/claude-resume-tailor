<#
  Shared helper: extract plain text from a .docx (no Word needed) or read a .txt.
  Dot-source this from other scripts:  . "$PSScriptRoot\lib_text.ps1"
#>
function Get-DocText {
  param([Parameter(Mandatory=$true)][string]$Path)
  if (-not (Test-Path -LiteralPath $Path)) { throw "Not found: $Path" }
  $ext = [System.IO.Path]::GetExtension($Path).ToLower()
  if ($ext -eq '.docx') {
    Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null
    $full = (Resolve-Path -LiteralPath $Path).Path
    $zip = [System.IO.Compression.ZipFile]::OpenRead($full)
    try {
      $entry = $zip.Entries | Where-Object { $_.FullName -eq 'word/document.xml' }
      if (-not $entry) { throw "No word/document.xml in $Path" }
      $sr = New-Object System.IO.StreamReader($entry.Open())
      $xml = $sr.ReadToEnd(); $sr.Close()
    } finally { $zip.Dispose() }
    $xml = $xml -replace '</w:p>', "`n"
    $xml = $xml -replace '<w:br[^>]*/>', "`n"
    $xml = $xml -replace '<w:tab[^>]*/>', ' '
    $t = $xml -replace '<[^>]+>', ''
    $t = $t -replace '&amp;','&' -replace '&lt;','<' -replace '&gt;','>' -replace '&quot;','"' -replace '&apos;',"'"
    return $t
  }
  return (Get-Content -Raw -LiteralPath $Path)
}
