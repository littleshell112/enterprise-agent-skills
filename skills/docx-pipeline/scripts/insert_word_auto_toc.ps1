param(
    [Parameter(Mandatory = $true)]
    [string]$Path,

    [Parameter(Mandatory = $true)]
    [ValidateRange(1, 8)]
    [int]$Levels
)

$ErrorActionPreference = 'Stop'
$resolvedPath = [System.IO.Path]::GetFullPath($Path)
if (-not (Test-Path -LiteralPath $resolvedPath -PathType Leaf)) {
    throw "DOCX file not found: $resolvedPath"
}

$word = $null
$document = $null
$buildingBlock = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.Templates.LoadBuildingBlocks()
    $document = $word.Documents.Open($resolvedPath, $false, $false)

    $insertStart = 0
    if ($document.TablesOfContents.Count -gt 0) {
        $oldToc = $document.TablesOfContents.Item(1)
        $insertStart = $oldToc.Range.Start
        $deleteStart = $oldToc.Range.Start
        $deleteEnd = $oldToc.Range.End
        $containingControl = $null

        for ($index = 1; $index -le $document.ContentControls.Count; $index++) {
            $control = $document.ContentControls.Item($index)
            if (
                $control.Range.Start -le $oldToc.Range.Start -and
                $control.Range.End -ge $oldToc.Range.End
            ) {
                $containingControl = $control
                break
            }
        }

        if ($null -ne $containingControl) {
            $containingControl.LockContentControl = $false
            $containingControl.LockContents = $false
            $deleteStart = $containingControl.Range.Start
            $deleteEnd = $containingControl.Range.End
            $insertStart = $deleteStart
        }
        elseif ($deleteStart -gt 0) {
            $probe = $document.Range([Math]::Max(0, $deleteStart - 2), $deleteStart)
            $previousParagraph = $probe.Paragraphs.Item(1)
            $previousText = $previousParagraph.Range.Text.Trim([char]13, [char]7, ' ')
            $previousStyle = ''
            try {
                $previousStyle = $previousParagraph.Style.NameLocal
            }
            catch {
                $previousStyle = [string]$previousParagraph.Style
            }
            if (
                $previousText -eq 'Table of Contents' -or
                $previousStyle -in @('TOC Title', 'TOC Heading')
            ) {
                $deleteStart = $previousParagraph.Range.Start
                $insertStart = $deleteStart
            }
        }

        $document.Range($deleteStart, $deleteEnd).Delete() | Out-Null
    }
    else {
        $placeholderRange = $document.Content.Duplicate
        $find = $placeholderRange.Find
        $find.ClearFormatting()
        $find.Text = '[[TOC]]'
        if ($find.Execute()) {
            $insertStart = $placeholderRange.Start
            $placeholderRange.Delete() | Out-Null
        }
        else {
            for ($index = 1; $index -le $document.Paragraphs.Count; $index++) {
                $paragraph = $document.Paragraphs.Item($index)
                $styleName = ''
                try {
                    $styleName = $paragraph.Style.NameLocal
                }
                catch {
                    $styleName = [string]$paragraph.Style
                }
                if ($styleName -eq 'Title') {
                    $insertStart = $paragraph.Range.End
                    break
                }
            }
        }
    }

    $preferredNames = @('Automatic Table 1')
    foreach ($preferredName in $preferredNames) {
        for ($templateIndex = 1; $templateIndex -le $word.Templates.Count; $templateIndex++) {
            $template = $word.Templates.Item($templateIndex)
            for ($entryIndex = 1; $entryIndex -le $template.BuildingBlockEntries.Count; $entryIndex++) {
                $entry = $template.BuildingBlockEntries.Item($entryIndex)
                if (
                    $entry.Type.Index -eq 14 -and
                    $entry.Name -eq $preferredName
                ) {
                    $buildingBlock = $entry
                    break
                }
            }
            if ($null -ne $buildingBlock) {
                break
            }
        }
        if ($null -ne $buildingBlock) {
            break
        }
    }

    if ($null -eq $buildingBlock) {
        for ($templateIndex = 1; $templateIndex -le $word.Templates.Count; $templateIndex++) {
            $template = $word.Templates.Item($templateIndex)
            for ($entryIndex = 1; $entryIndex -le $template.BuildingBlockEntries.Count; $entryIndex++) {
                $entry = $template.BuildingBlockEntries.Item($entryIndex)
                if (
                    $entry.Type.Index -eq 14 -and
                    $entry.Name -notmatch 'Manual'
                ) {
                    $buildingBlock = $entry
                    break
                }
            }
            if ($null -ne $buildingBlock) {
                break
            }
        }
    }

    if ($null -eq $buildingBlock) {
        throw 'The built-in Automatic Table 1 building block was not found.'
    }

    $target = $document.Range($insertStart, $insertStart)
    $buildingBlock.Insert($target, $true) | Out-Null
    if ($document.TablesOfContents.Count -lt 1) {
        throw 'The building block was inserted, but Word did not recognize a table of contents.'
    }

    $toc = $document.TablesOfContents.Item(1)
    $toc.UseHeadingStyles = $true
    $toc.UpperHeadingLevel = 1
    $toc.LowerHeadingLevel = $Levels
    $toc.IncludePageNumbers = $true
    $toc.RightAlignPageNumbers = $true
    $toc.UseHyperlinks = $true
    for ($level = 1; $level -le $Levels; $level++) {
        try {
            $toc.HeadingStyles.Add("H$level", $level) | Out-Null
        }
        catch {}
    }
    $toc.Update()
    $document.Fields.Update() | Out-Null
    $document.Save()

    Write-Output "[INFO] Inserted Word built-in Automatic Table 1; levels: 1-$Levels"
}
finally {
    if ($null -ne $document) {
        $document.Close($false)
    }
    if ($null -ne $word) {
        $word.Quit()
    }
    if ($null -ne $buildingBlock) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($buildingBlock)
    }
    if ($null -ne $document) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($document)
    }
    if ($null -ne $word) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
