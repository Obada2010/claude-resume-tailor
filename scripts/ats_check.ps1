<#
  ATS keyword gap-check. Extracts the most salient keywords/phrases from a job
  description and reports which appear in the resume and which are MISSING.
    Usage: pwsh ats_check.ps1 -Resume "<resume.docx|.txt>" -JD "<jd.txt|.docx>" [-Top 30]
  Heuristic, not a real ATS — use the MISSING list as candidates to work in TRUTHFULLY.
#>
param(
  [Parameter(Mandatory=$true)][string]$Resume,
  [Parameter(Mandatory=$true)][string]$JD,
  [int]$Top = 30
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\lib_text.ps1"

$resumeText = Get-DocText $Resume
$jdText     = Get-DocText $JD

$stop = @('a','an','the','and','or','but','of','to','in','on','for','with','as','by','at','from','into',
  'your','you','our','we','will','are','is','be','been','being','this','that','these','those','it','its',
  'their','them','they','he','she','his','her','who','which','what','when','where','how','why','can','could',
  'may','might','should','would','including','include','includes','included','such','etc','across','within',
  'while','also','more','most','other','others','than','then','so','not','no','do','does','did','done','make',
  'makes','making','part','well','strong','solid','good','great','ability','able','experience','experiences',
  'years','year','equivalent','expertise','qualifications','skills','capabilities','responsibilities','required',
  'preferred','plus','day','daily','about','have','has','had','was','were','if','out','up','down','over','under',
  'again','further','once','all','any','each','few','some','only','own','same','very','just','because','through',
  'during','before','after','between','both','either','neither','per','via','candidate','candidates','role','team',
  'teams','help','helping','work','working','use','used','using','need','needs','want','like','new','non')
$stopH = @{}; foreach ($s in $stop) { $stopH[$s] = $true }

function Normalize([string]$s) {
  $s = $s.ToLower()
  $s = $s -replace '[^a-z0-9+#/&\- ]', ' '
  $s = $s -replace '\s+', ' '
  return $s.Trim()
}
$jdNorm  = Normalize $jdText
$resNorm = Normalize $resumeText
$tokens  = @($jdNorm -split ' ' | Where-Object { $_.Length -ge 2 })

$uni = @{}
foreach ($t in $tokens) {
  if ($stopH.ContainsKey($t)) { continue }
  if ($uni.ContainsKey($t)) { $uni[$t]++ } else { $uni[$t] = 1 }
}
$bi = @{}
for ($i = 0; $i -lt $tokens.Count - 1; $i++) {
  $a = $tokens[$i]; $b = $tokens[$i + 1]
  if ($stopH.ContainsKey($a) -or $stopH.ContainsKey($b)) { continue }
  $key = "$a $b"
  if ($bi.ContainsKey($key)) { $bi[$key]++ } else { $bi[$key] = 1 }
}

# Candidate keywords: top bigrams (phrases) + top unigrams, by frequency
$cand = New-Object System.Collections.ArrayList
$bi.GetEnumerator()  | Sort-Object Value -Descending | Select-Object -First ([int]($Top/2)) | ForEach-Object { [void]$cand.Add([pscustomobject]@{ term=$_.Key; freq=$_.Value }) }
$uni.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First $Top              | ForEach-Object { [void]$cand.Add([pscustomobject]@{ term=$_.Key; freq=$_.Value }) }

# De-dupe, keep highest freq, cap to $Top
$seen = @{}; $final = New-Object System.Collections.ArrayList
foreach ($c in ($cand | Sort-Object freq -Descending)) {
  if ($seen.ContainsKey($c.term)) { continue }
  $seen[$c.term] = $true
  [void]$final.Add($c)
  if ($final.Count -ge $Top) { break }
}

$present = New-Object System.Collections.ArrayList
$missing = New-Object System.Collections.ArrayList
foreach ($c in $final) {
  $rx = "\b" + [regex]::Escape($c.term) + "\b"
  if ([regex]::IsMatch($resNorm, $rx)) { [void]$present.Add($c) } else { [void]$missing.Add($c) }
}
$total = $final.Count
$score = if ($total -gt 0) { [math]::Round(100.0 * $present.Count / $total) } else { 0 }

Write-Output ("ATS KEYWORD COVERAGE: {0}%  ({1}/{2} salient JD keywords found in resume)" -f $score, $present.Count, $total)
Write-Output ""
Write-Output "MISSING  (work in truthfully if you genuinely have it):"
if ($missing.Count -eq 0) { Write-Output "  (none)" }
foreach ($m in ($missing | Sort-Object freq -Descending)) { Write-Output ("  - {0}  (JD x{1})" -f $m.term, $m.freq) }
Write-Output ""
Write-Output "PRESENT:"
foreach ($p in ($present | Sort-Object freq -Descending)) { Write-Output ("  + {0}  (JD x{1})" -f $p.term, $p.freq) }
