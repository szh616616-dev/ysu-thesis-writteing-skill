param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [Parameter(Mandatory=$true)][string]$OutputPath,
    [double]$CenterTabPt = 218.30,   # 18.19 chars @ 12pt (4366 twips, YSU A4 center)
    [double]$RightTabPt  = 436.55    # 36.38 chars @ 12pt (8731 twips, YSU A4 right)
)
<#
.SYNOPSIS
    Batch-convert all display (\[ ... \]) and inline ($...$) LaTeX equations in a .docx
    file into native MathType 7.0 (Equation.DSMT4) OLE objects via Word COM.
.NOTES
    Supports BOTH:
      - Tab-stop display equation paragraphs (`\t\[ ... \]\t(3-1)` with center/right tab stops, e.g. YSU 18.19/36.38 chars)
      - Legacy 1x3 borderless equation tables
    Preserves exact single leading/trailing tab stops around converted display OLE objects.
#>
$ErrorActionPreference = 'Stop'
$inFull = (Resolve-Path $InputPath).Path
$outFull = [System.IO.Path]::GetFullPath($OutputPath)
$outDir = [System.IO.Path]::GetDirectoryName($outFull)
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
Copy-Item -LiteralPath $inFull -Destination $outFull -Force

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($outFull)
    $convertedDisplay = 0
    $convertedInline = 0

    # 1a) Convert tab-stop display equation paragraphs (`\t\[ ... \]\t(3-1)`) via native Word wildcard Find
    $guardD = 0
    while ($guardD -lt 300) {
        $rng = $doc.Content
        $f = $rng.Find
        $f.ClearFormatting()
        $f.Text = '\\\[*\\\]'
        $f.MatchWildcards = $true
        $f.Forward = $true
        $f.Wrap = 0
        $ok = $f.Execute()
        if (-not $ok) { break }
        # Skip if inside a 1x3 table (handled below)
        if ($rng.Information(12)) {
            # Inside table cell
            $rng.Select()
            $word.Run('MTCommand_TeXToggle')
            $p = $rng.Paragraphs.Item(1)
            if ($p.Range.Text.StartsWith("`t")) {
                $p.Range.Characters.Item(1).Delete() | Out-Null
            }
            $p.Alignment = 1
        } else {
            # Standalone tab-stop paragraph: select exact \[ ... \] span and toggle
            $p = $rng.Paragraphs.Item(1)
            $rng.Select()
            $word.Run('MTCommand_TeXToggle')
            # Normalize extra leading tab if MathType display toggle inserted a second tab
            while ($p.Range.Text.StartsWith("`t`t")) {
                $p.Range.Characters.Item(1).Delete() | Out-Null
            }
            # Ensure paragraph stays left-aligned and enforce exact center/right tab stops (overrides MTDisplayEquation default)
            $p.Alignment = 0
            $p.TabStops.ClearAll()
            $p.TabStops.Add($CenterTabPt, 1) | Out-Null   # wdAlignTabCenter = 1
            $p.TabStops.Add($RightTabPt, 2) | Out-Null    # wdAlignTabRight  = 2
            $p.LineSpacingRule = 3                        # wdLineSpaceAtLeast = 3
            $p.LineSpacing = 22.0
        }
        $convertedDisplay++
        $guardD++
    }
    Write-Output "Display equations converted: $convertedDisplay"

    # 2) Convert all inline equations $...$ via native Word wildcard Find
    $guard = 0
    while ($guard -lt 600) {
        $rng = $doc.Content
        $f = $rng.Find
        $f.ClearFormatting()
        $f.Text = '\$*\$'
        $f.MatchWildcards = $true
        $f.Forward = $true
        $f.Wrap = 0
        $ok = $f.Execute()
        if (-not $ok) { break }
        $rng.Select()
        $word.Run('MTCommand_TeXToggle')
        $convertedInline++
        $guard++
        if ($convertedInline % 25 -eq 0) {
            Write-Output "Progress: inline=$convertedInline"
        }
    }

    $doc.Save()

    # 3) Verify OLE count and check for any leftover $ or \[
    $oleCount = 0
    foreach ($s in $doc.InlineShapes) {
        if ($s.Type -eq 1) { $oleCount++ }
    }
    $fullText = $doc.Content.Text
    $remDollar = ([regex]::Matches($fullText, '\$')).Count
    $remBracket = ([regex]::Matches($fullText, '\\\[')).Count
    Write-Output "DONE! ConvertedDisplay=$convertedDisplay, ConvertedInline=$convertedInline, TotalMathTypeOLE=$oleCount, RemainingDollar=$remDollar, RemainingBracket=$remBracket"
    $doc.Close($false)
}
finally {
    $word.Quit()
}
