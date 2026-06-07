<#
  Scans a resume / cover letter for "AI-written" tells and weak (vague) verbs.
    Usage: pwsh ai_fingerprint_scan.ps1 -File "<resume.docx|cover.docx|.txt>"
  Prints flagged terms with counts and a TELL SCORE (lower is better). Use the
  output to reword toward concrete, human-sounding language. See reference/style-and-ats-guide.md.
#>
param([Parameter(Mandatory=$true)][string]$File)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\lib_text.ps1"

$text = Get-DocText $File
$low  = $text.ToLower()

# AI clichés / filler / hype words
$cliches = @('leverage','leveraged','leveraging','delve','delved','seamless','seamlessly','robust',
  'cutting-edge','synergy','synergies','tapestry','game-changer','game-changing','best-in-class',
  'world-class','thought leader','move the needle','circle back','low-hanging fruit','unlock','unlocking',
  'harness','harnessing','ever-evolving','ever-changing','fast-paced','meticulous','meticulously','underscore',
  'underscores','pivotal','testament','realm','realms','landscape','vibrant','myriad','plethora','commendable',
  'noteworthy','embark','embarked','elevate','elevated','elevating','foster','fostering','showcase','showcasing',
  'results-driven','detail-oriented','team player','go-getter','proven track record','passionate','wide range of',
  'deep dive','holistic','paradigm','spearhead','furthermore','moreover','additionally','in today','navigate the complexities')

# Weak / vague verbs (verb-discipline: prefer concrete action verbs, don't overclaim)
$weak = @('responsible for','worked on','helped','assisted','involved in','participated in','tasked with',
  'utilized','utilize','utilizing','in charge of','duties included','contributed to','supported in')

function Count-Term([string]$hay, [string]$needle) {
  $rx = '\b' + [regex]::Escape($needle) + '\b'
  return ([regex]::Matches($hay, $rx)).Count
}

$cliHits  = foreach ($c in $cliches) { $n = Count-Term $low $c; if ($n -gt 0) { [pscustomobject]@{ term=$c; count=$n } } }
$weakHits = foreach ($w in $weak)    { $n = Count-Term $low $w; if ($n -gt 0) { [pscustomobject]@{ term=$w; count=$n } } }

$emDash = ([regex]::Matches($text, [regex]::Escape([char]0x2014))).Count   # —
$emFlag = $emDash -gt 4

Write-Output "AI-FINGERPRINT SCAN"
Write-Output "==================="
Write-Output ("Em-dash (-- / em) count: {0}  {1}" -f $emDash, $(if ($emFlag) { "[HIGH - reads as AI; aim for <=3, vary punctuation]" } else { "[ok]" }))
Write-Output ""
Write-Output "Cliche / hype / filler:"
if (-not $cliHits) { Write-Output "  (none)" } else { foreach ($h in ($cliHits | Sort-Object count -Descending)) { Write-Output ("  ! {0}  (x{1})" -f $h.term, $h.count) } }
Write-Output ""
Write-Output "Weak / vague verbs (verb-discipline):"
if (-not $weakHits) { Write-Output "  (none)" } else { foreach ($h in ($weakHits | Sort-Object count -Descending)) { Write-Output ("  ! {0}  (x{1})" -f $h.term, $h.count) } }
Write-Output ""

$distinct = (@($cliHits).Count) + (@($weakHits).Count) + $(if ($emFlag) { 1 } else { 0 })
$verdict = if ($distinct -eq 0) { "CLEAN" } elseif ($distinct -le 2) { "MINOR - quick polish" } else { "REVIEW - several tells, reword" }
Write-Output ("TELL SCORE: {0} distinct flags  -> {1}" -f $distinct, $verdict)
