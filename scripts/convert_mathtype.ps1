param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [Parameter(Mandatory=$true)][string]$OutputPath
)
<#
.SYNOPSIS
    Batch-convert all display (\[ ... \]) and inline ($...$) LaTeX equations in a .docx
    file into native MathType 7.0 (Equation.DSMT4) OLE objects via Word COM.
.NOTES
    Requires Microsoft Word with MathType 7.0 Word Add-in (MTCommand_TeXToggle) installed.
    Avoids manual offset drift by using native Word wildcard Find for inline formulas,
    and avoids headless Word hangs by not calling ExportAsFixedFormat in the same session.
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

    # 1) Convert all display equations \[ ... \] inside borderless 1x3 equation tables or standalone paragraphs
    foreach ($tbl in $doc.Tables) {
        if ($tbl.Rows.Count -eq 1 -and $tbl.Columns.Count -eq 3) {
            $cell = $tbl.Cell(1, 2)
            $txt = $cell.Range.Text
            if ($txt -match '\\\[.*\\\]') {
                $rng = $cell.Range
                $rng.MoveEnd(1, -1) | Out-Null
                $rng.Select()
                $word.Run('MTCommand_TeXToggle')
                $p = $cell.Range.Paragraphs.Item(1)
                if ($p.Range.Text.StartsWith("`t")) {
                    $p.Range.Characters.Item(1).Delete() | Out-Null
                }
                $p.Alignment = 1
                $convertedDisplay++
            }
        }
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
