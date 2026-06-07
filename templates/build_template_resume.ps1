<#
  Generates a generic one-page template resume (.docx + .pdf) for a fictional person.
  Users start from this, replace the content with their own real details, then run the
  tailor-resume skill against it. Requires Microsoft Word (Windows).
    Usage: pwsh build_template_resume.ps1 [-OutDocx "<path.docx>"]
#>
param([string]$OutDocx = "$PSScriptRoot\resume-template.docx")
$ErrorActionPreference = 'Stop'
$OutDocx = [System.IO.Path]::GetFullPath($OutDocx)

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $null
try {
  $doc = $word.Documents.Add()
  $ps = $doc.PageSetup
  $rightPos = $ps.PageWidth - $ps.LeftMargin - $ps.RightMargin
  $sel = $word.Selection

  function P {
    param($text, $size = 11, [bool]$bold = $false, [int]$align = 0,
          [bool]$border = $false, [bool]$bullet = $false, [bool]$rightTab = $false,
          $spaceBefore = 0, $spaceAfter = 2)
    if ($bullet) { $sel.Style = $doc.Styles.Item(-49) } else { $sel.Style = $doc.Styles.Item(-1) }
    $pf = $sel.ParagraphFormat
    $pf.Alignment = $align; $pf.SpaceBefore = $spaceBefore; $pf.SpaceAfter = $spaceAfter
    $pf.TabStops.ClearAll()
    if ($rightTab) { [void]$pf.TabStops.Add($rightPos, 2, 0) }
    $bb = $pf.Borders.Item(-3); if ($border) { $bb.LineStyle = 1; $bb.LineWidth = 6 } else { $bb.LineStyle = 0 }
    $f = $sel.Font; $f.Name = 'Calibri'; $f.Size = $size; $f.Bold = $bold; $f.Italic = $false; $f.Underline = 0; $f.Color = -16777216
    $sel.TypeText($text); $sel.TypeParagraph()
  }
  function Role {
    param($name, $date)
    $sel.Style = $doc.Styles.Item(-1)
    $pf = $sel.ParagraphFormat; $pf.Alignment = 0; $pf.SpaceBefore = 4; $pf.SpaceAfter = 2
    $pf.TabStops.ClearAll(); [void]$pf.TabStops.Add($rightPos, 2, 0); $pf.Borders.Item(-3).LineStyle = 0
    $f = $sel.Font; $f.Name = 'Calibri'; $f.Size = 11; $f.Italic = $false; $f.Underline = 0; $f.Color = -16777216
    $f.Bold = $true;  $sel.TypeText($name)
    $f.Bold = $false; $sel.TypeText("`t" + $date)
    $sel.TypeParagraph()
  }
  function Skill {
    param($label, $rest)
    $sel.Style = $doc.Styles.Item(-1)
    $pf = $sel.ParagraphFormat; $pf.Alignment = 0; $pf.SpaceBefore = 0; $pf.SpaceAfter = 2
    $pf.TabStops.ClearAll(); $pf.Borders.Item(-3).LineStyle = 0
    $f = $sel.Font; $f.Name = 'Calibri'; $f.Size = 11; $f.Italic = $false; $f.Underline = 0; $f.Color = -16777216
    $f.Bold = $true;  $sel.TypeText($label)
    $f.Bold = $false; $sel.TypeText(" " + $rest)
    $sel.TypeParagraph()
  }

  P "Alex Morgan" 20 $true 1 $false $false $false 0 0
  P "San Francisco, CA | (555) 010-0123 | alex.morgan@example.com | linkedin.com/in/alex-morgan" 10 $false 1 $false $false $false 0 8

  P "EDUCATION" 12 $true 0 $true $false $false 0 4
  Role "MBA, Northstar School of Business" "2019 - 2021"
  P "Concentration in Product Management | Boston, MA" 10 $false 0 $false $false $false 0 4
  Role "B.S. in Computer Science, Cascade State University" "2013 - 2017"
  P "Graduated with Honors | Austin, TX" 10 $false 0 $false $false $false 0 6

  P "EXPERIENCE" 12 $true 0 $true $false $false 0 4
  Role "Product Manager, Acme Analytics" "2021 - Present"
  P "Led product strategy and roadmap for a SaaS analytics platform serving 2M+ monthly users." 11 $false 0 $false $true
  P "Launched three major features that increased user activation by 25%." 11 $false 0 $false $true
  P "Partnered with engineering and design to ship quarterly releases on schedule." 11 $false 0 $false $true
  P "Analyzed product metrics and ran A/B tests to prioritize the roadmap." 11 $false 0 $false $true
  Role "Software Engineer, Globex Corp" "2017 - 2019"
  P "Built and shipped customer-facing web features in React and TypeScript." 11 $false 0 $false $true
  P "Automated a manual reporting workflow, saving the team 10+ hours per week." 11 $false 0 $false $true
  P "Worked with product managers to turn requirements into delivered features." 11 $false 0 $false $true

  P "ACHIEVEMENTS & LEADERSHIP" 12 $true 0 $true $false $false 6 4
  P "Winner, Northstar Hackathon 2018 for a data-visualization prototype." 11 $false 0 $false $true
  P "Mentored five junior engineers and authored the team onboarding guide." 11 $false 0 $false $true

  P "SKILLS" 12 $true 0 $true $false $false 6 4
  Skill "Product Management:" "Roadmap & Prioritization, Go-to-Market, Stakeholder Management, User Research, A/B Testing"
  Skill "Technical:" "SQL, Python, Power BI, Data Analysis, React & TypeScript"
  Skill "Domain Expertise:" "SaaS Products, Analytics, Program Management"

  $doc.SaveAs2($OutDocx, 16)
  $pdf = [System.IO.Path]::ChangeExtension($OutDocx, '.pdf')
  $doc.ExportAsFixedFormat($pdf, 17)
  Write-Output ("PAGES=" + $doc.ComputeStatistics(2))
  Write-Output ("DOCX=" + $OutDocx)
  Write-Output ("PDF=" + $pdf)
}
finally {
  if ($doc) { try { $doc.Close($false) } catch {} }
  $word.Quit()
}
