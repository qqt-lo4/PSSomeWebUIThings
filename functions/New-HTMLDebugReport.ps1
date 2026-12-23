function New-HTMLDebugReport {
    <#
    .SYNOPSIS
        Generates a debug HTML report with sample tables covering the main
        rendering scenarios. Used to iterate on UI features (sort, filter,
        sticky headers, range filters, ...) without running a long data
        collection pipeline.

    .DESCRIPTION
        Builds a self-contained HTML report whose sections each exercise a
        specific aspect of the reporting stack:
          - Numeric columns          (sort, range filter, large/negative/decimal)
          - Date columns             (sort, range filter, various formats)
          - String columns           (substring search, dedup of unique values)
          - Boolean / status columns (DisabledFlagProperty, RowFilters)
          - Long tables              (sticky thead, internal scroll)
          - Wide tables              (column resize, sticky title on page scroll)
          - LinkableColumns          (cross-section navigation)
          - Empty / NoData section   (placeholder message)

        Output is dropped in -FolderPath as Debug_<timestamp>.html. Use
        -OpenAfter to launch it in the default browser.

    .PARAMETER FolderPath
        Destination folder for the report. Must exist.

    .PARAMETER OpenAfter
        Open the generated file in the default browser when done.

    .OUTPUTS
        [System.IO.FileInfo] The generated HTML file.

    .EXAMPLE
        New-HTMLDebugReport -FolderPath "C:\Temp" -OpenAfter

    .NOTES
        Author  : Loïc Ade
        Version : 1.0.0

        1.0.0 (2026-05-22) - Initial version
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)]
        [string]$FolderPath,

        [switch]$OpenAfter
    )

    Process {
        if (-not (Test-Path $FolderPath -PathType Container)) {
            throw "Folder does not exist: $FolderPath"
        }

        $sTimestamp = Get-Date -Format "yyyy-MM-dd_HH-mm-ss"
        $sFilePath  = Join-Path $FolderPath "Debug_${sTimestamp}.html"

        $aSectionFiles = @()
        $iTocIndex     = 0
        $iTotal        = 0
        $aTabs         = @('Basic', 'Scaling', 'Advanced')

        # -------------------------------------------------------------------
        # Tab "basic" : one section per primitive column type, so sort and
        # filter behaviour can be validated in isolation.
        # -------------------------------------------------------------------

        # --- Numeric showcase ----------------------------------------------
        $aNumberData = 1..25 | ForEach-Object {
            [PSCustomObject][ordered]@{
                id          = $_
                count       = Get-Random -Min 0    -Max 1000
                ratio       = [math]::Round((Get-Random -Min 0 -Max 100) / 100.0, 3)
                delta       = Get-Random -Min -500 -Max 500
                large       = Get-Random -Min 100000 -Max 9999999
                description = "Numeric sample #$_"
            }
        }
        $sId = "sec_$iTocIndex"; $iTocIndex++
        $aSectionFiles += ConvertTo-HTMLSectionV2 -Title "Numeric column showcase" -Id $sId `
            -Data $aNumberData -Tab 'Basic' `
            -NameProperty 'description' -DetectAllColumns -NoSort
        $iTotal += $aNumberData.Count

        # --- Date showcase -------------------------------------------------
        # Mix of recent, old, and time-of-day variants so date sort, range
        # filter, and the +1-day max boundary all get exercised.
        $aDateData = @()
        $dtNow = Get-Date
        foreach ($i in 1..20) {
            $dtRandom = $dtNow.AddDays(-1 * (Get-Random -Min 1 -Max 730)).AddHours(-1 * (Get-Random -Min 0 -Max 23)).AddMinutes(-1 * (Get-Random -Min 0 -Max 59))
            $aDateData += [PSCustomObject][ordered]@{
                id            = $i
                event         = "Event $i"
                whenCreated   = $dtRandom
                whenChanged   = $dtRandom.AddHours((Get-Random -Min 1 -Max 240))
                daysSinceSeen = [int]($dtNow - $dtRandom).TotalDays
            }
        }
        $sId = "sec_$iTocIndex"; $iTocIndex++
        $aSectionFiles += ConvertTo-HTMLSectionV2 -Title "Date column showcase" -Id $sId `
            -Data $aDateData -Tab 'Basic' `
            -NameProperty 'event' -DetectAllColumns -NoSort
        $iTotal += $aDateData.Count

        # --- String / mixed showcase ---------------------------------------
        $aStrings  = @('alpha','beta','gamma','delta','epsilon','zeta','eta','theta')
        $aDepts    = @('Engineering','Sales','Finance','IT','Legal','HR')
        $aStatuses = @('Active','Pending','Disabled','Archived')
        $aMixedData = @()
        foreach ($i in 1..30) {
            $aMixedData += [PSCustomObject][ordered]@{
                id          = $i
                code        = $aStrings[(Get-Random -Min 0 -Max $aStrings.Count)] + "-" + $i.ToString('00')
                department  = $aDepts[(Get-Random -Min 0 -Max $aDepts.Count)]
                status      = $aStatuses[(Get-Random -Min 0 -Max $aStatuses.Count)]
                amount      = [math]::Round((Get-Random -Min 100 -Max 99999) / 100.0, 2)
                lastSeen    = $dtNow.AddDays(-1 * (Get-Random -Min 0 -Max 365))
                isCritical  = [bool](Get-Random -Min 0 -Max 2)
            }
        }
        $sId = "sec_$iTocIndex"; $iTocIndex++
        $aSectionFiles += ConvertTo-HTMLSectionV2 -Title "Mixed column types" -Id $sId `
            -Data $aMixedData -Tab 'Basic' `
            -NameProperty 'code' -DetectAllColumns -NoSort
        $iTotal += $aMixedData.Count

        # -------------------------------------------------------------------
        # Tab "scaling" : volume scenarios (tall / wide tables) to validate
        # sticky thead, sticky section title on page scroll, and column
        # resize without sibling-redistribution.
        # -------------------------------------------------------------------

        # --- Tall table (sticky thead test) --------------------------------
        $aTallData = 1..250 | ForEach-Object {
            [PSCustomObject][ordered]@{
                row         = $_
                name        = "Row $($_.ToString('000'))"
                category    = @('A','B','C','D','E')[$_ % 5]
                value       = Get-Random -Min 0 -Max 10000
                quartile    = [math]::Ceiling($_ / 62.5)
                description = "Filler text for row $_"
            }
        }
        $sId = "sec_$iTocIndex"; $iTocIndex++
        $aSectionFiles += ConvertTo-HTMLSectionV2 -Title "Tall table (250 rows)" -Id $sId `
            -Data $aTallData -Tab 'Scaling' `
            -NameProperty 'name' -DetectAllColumns -NoSort
        $iTotal += $aTallData.Count

        # --- Wide table (column resize / sticky title test) ----------------
        # 20 columns of plausible attributes so horizontal scrolling kicks
        # in and the resize handles can be exercised side-by-side.
        $aWideData = @()
        foreach ($i in 1..30) {
            $h = [ordered]@{ id = $i }
            foreach ($j in 1..20) {
                $h["col_$($j.ToString('00'))"] = "v$j-r$i"
            }
            $aWideData += [PSCustomObject]$h
        }
        $sId = "sec_$iTocIndex"; $iTocIndex++
        $aSectionFiles += ConvertTo-HTMLSectionV2 -Title "Wide table (20 columns)" -Id $sId `
            -Data $aWideData -Tab 'Scaling' `
            -NameProperty 'id' -DetectAllColumns -NoSort
        $iTotal += $aWideData.Count

        # --- Very wide table (40 columns) ----------------------------------
        # Forces the table noticeably wider than any reasonable viewport so
        # the table-container horizontal scrollbar, the sticky thead, and
        # the column-resize handles all get exercised at the extreme.
        $aVeryWideData = @()
        foreach ($i in 1..15) {
            $h = [ordered]@{ id = $i }
            foreach ($j in 1..40) {
                $h["col_$($j.ToString('00'))"] = "v$j-r$i"
            }
            $aVeryWideData += [PSCustomObject]$h
        }
        $sId = "sec_$iTocIndex"; $iTocIndex++
        $aSectionFiles += ConvertTo-HTMLSectionV2 -Title "Very wide table (40 columns)" -Id $sId `
            -Data $aVeryWideData -Tab 'Scaling' `
            -NameProperty 'id' -DetectAllColumns -NoSort
        $iTotal += $aVeryWideData.Count

        # -------------------------------------------------------------------
        # Tab "advanced" : interactive features (row filters, linkable
        # columns, disabled-row flagging, empty placeholder).
        # -------------------------------------------------------------------

        # --- DisabledFlagProperty + RowFilters -----------------------------
        $aDisabledData = @()
        foreach ($i in 1..20) {
            $bAlive = [bool](Get-Random -Min 0 -Max 2)
            $aDisabledData += [PSCustomObject][ordered]@{
                policy   = "Policy-$($i.ToString('00'))"
                target   = $aDepts[(Get-Random -Min 0 -Max $aDepts.Count)]
                hits     = if ($bAlive) { Get-Random -Min 1 -Max 9999 } else { 0 }
                reviewed = $dtNow.AddDays(-1 * (Get-Random -Min 0 -Max 90))
                isAlive  = $bAlive
            }
        }
        $sId = "sec_$iTocIndex"; $iTocIndex++
        $aSectionFiles += ConvertTo-HTMLSectionV2 -Title "Disabled-flag + row filter" -Id $sId `
            -Data $aDisabledData -Tab 'Advanced' `
            -NameProperty 'policy' -DetectAllColumns -NoSort `
            -DisabledFlagProperty 'isAlive' `
            -RowFilters @(
                @{ Label = 'Hide dead policies (isAlive = false)'; HideFlag = 'd'; Default = $true }
            )
        $iTotal += $aDisabledData.Count

        # --- LinkableColumns showcase --------------------------------------
        # The summary points at the detail sections via NameProperty match.
        $aGroupSummary = @()
        $aDetailSections = @()
        foreach ($i in 1..5) {
            $sGroup = "group-$i"
            $aGroupSummary += [PSCustomObject][ordered]@{
                groupName   = $sGroup
                memberCount = $i * 4
                owner       = "owner$i@example.com"
            }
            $aMembers = 1..($i * 4) | ForEach-Object {
                [PSCustomObject][ordered]@{
                    member = "user$_@example.com"
                    role   = @('admin','editor','reader')[$_ % 3]
                    since  = $dtNow.AddDays(-1 * $_)
                }
            }
            $sId = "sec_$iTocIndex"; $iTocIndex++
            $aDetailSections += ConvertTo-HTMLSectionV2 -Title $sGroup -Id $sId `
                -Data $aMembers -Tab 'Advanced' `
                -NameProperty 'member' -DetectAllColumns -NoSort
        }
        $sId = "sec_$iTocIndex"; $iTocIndex++
        $aSectionFiles += ConvertTo-HTMLSectionV2 -Title "Linkable columns (click groupName)" -Id $sId `
            -Data $aGroupSummary -Tab 'Advanced' `
            -NameProperty 'groupName' -DetectAllColumns -NoSort `
            -LinkableColumns 'groupName'
        $aSectionFiles += $aDetailSections
        $iTotal += $aGroupSummary.Count

        # --- Empty section -------------------------------------------------
        $sId = "sec_$iTocIndex"; $iTocIndex++
        $aSectionFiles += ConvertTo-HTMLSectionV2 -Title "Empty section placeholder" -Id $sId `
            -Tab 'Advanced' `
            -EmptyMessage "Nothing collected for this scenario - this is the fallback message."

        # -------------------------------------------------------------------
        # Assemble the report
        # -------------------------------------------------------------------
        New-HTMLReport `
            -Title "HTML Render Debug" -Brand "Debug" `
            -DeviceInfo "Debug report - $sTimestamp - $iTotal sample rows" `
            -Tabs $aTabs `
            -SectionFiles $aSectionFiles `
            -FilePath $sFilePath `
            -ObjectCount $iTotal | Out-Null

        $oFile = Get-Item $sFilePath
        Write-Host "Debug report : $sFilePath" -ForegroundColor Cyan
        if ($OpenAfter) {
            Start-Process $sFilePath
        }
        return $oFile
    }
}
