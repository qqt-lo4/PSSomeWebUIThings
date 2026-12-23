function ConvertTo-HTMLSectionV2 {
    <#
    .SYNOPSIS
        Converts an array of objects into an HTML section with JSON-backed data rendering.

    .DESCRIPTION
        Generates a lightweight HTML section block containing metadata and a JSON data payload.
        The table is rendered client-side from the JSON data by JavaScript.
        Column schemas are deduplicated: sections sharing the same columns reference a shared
        schema ID instead of repeating headers.

        This is the V2 replacement for ConvertTo-HTMLSection, producing significantly smaller
        output files (JSON vs repeated HTML table rows and headers).

    .PARAMETER Title
        The display title of the section.

    .PARAMETER Id
        Unique HTML id for the section.

    .PARAMETER Data
        Array of PSObjects to display in the table.

    .PARAMETER Tab
        The tab name this section belongs to.

    .PARAMETER Context
        The context/filter group.

    .PARAMETER Legend
        Optional legend text displayed below the section.

    .PARAMETER HiddenCols
        Column names to hide by default.

    .PARAMETER NameProperty
        The property used as the object name. Default: "name".

    .PARAMETER SortProperty
        Property to sort by. Default: sort by NameProperty.

    .PARAMETER PasswordPatterns
        Patterns for password field detection.

    .PARAMETER ShowPasswords
        If true, passwords are shown as-is.

    .PARAMETER DetectAllColumns
        If set, scans all objects for property names (not just the first).

    .OUTPUTS
        [string] Path to temp file containing the HTML section.
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)]
        [string]$Title,

        [Parameter(Mandatory)]
        [string]$Id,

        [array]$Data,

        [string]$Tab,

        [string]$Context,

        [string]$Legend,

        [string[]]$VisibleCols,

        [string[]]$ColumnOrder,

        [string[]]$HiddenCols = @(),

        [string]$NameProperty = "name",

        # Sort columns and direction. Accepts a mixed array of:
        #   - string                 : ASC on that property
        #   - hashtable @{col='DESC'}: explicit direction per
        #                              property (ASC / DESC,
        #                              case-insensitive)
        # Examples:
        #   -SortProperty 'name'                                # ASC by name
        #   -SortProperty @{ launchDatetime = 'DESC' }          # DESC by date
        #   -SortProperty @( @{ severity = 'DESC' }, 'qid' )    # severity DESC then qid ASC
        # When omitted, the section falls back to ascending sort
        # on -NameProperty.
        [object[]]$SortProperty,

        [string[]]$PasswordPatterns = @('password', 'secret', 'passphrase', 'community', 'pre-shared'),

        [object]$LinkableColumns,

        # Column names whose values should be injected as raw HTML
        # in the cell (via innerHTML) instead of HTML-encoded text.
        # Use for columns carrying upstream-formatted markup, e.g.
        # Qualys KB Solution / Diagnosis fields with <A HREF=...>
        # links and <P> / <BR> structure. Trust the source - any
        # HTML in the value goes straight into the DOM.
        [string[]]$HtmlColumns,

        # Column names whose values are structured data (arrays of
        # objects, deep hashtables) that read poorly inline. The caller
        # declares them explicitly - no content-type guessing at render
        # time - and each value is emitted as its raw JSON, which the
        # client renders as a truncated, clickable <code> chip that opens
        # the full payload in a JSON modal. Use for e.g. PAN-OS
        # routing-table / ecmp entries.
        [string[]]$JsonColumns,

        [string[]]$ListProperties,

        [switch]$ShowPasswords,

        [switch]$DetectAllColumns,

        [string]$EmptyMessage,

        # Custom property name used to mark a row as "disabled" (greyed out).
        # When set, ONLY this property is considered (the default enabled/disabled/status/state/action
        # detection is skipped). Row is dimmed when the value is $false / 'no' / 'disabled' / 0.
        [string]$DisabledFlagProperty,

        # Optional row-filter checkboxes shown above the table. Each item is a
        # hashtable with:
        #   Label    : checkbox label shown to the user
        #   HideFlag : row flag character ('d' = disabled, 'i' = inherited)
        #              hidden when the box is checked
        #   Default  : whether the checkbox is checked at load time
        # Example: @(@{Label='Hide rows without in-scope settings'; HideFlag='d'; Default=$true})
        [hashtable[]]$RowFilters,

        # Disable the automatic sort-by-NameProperty. Use when the caller has
        # already sorted the data in a specific order that must be preserved.
        [switch]$NoSort
    )

    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

    # Empty section with message - only fires when there really is no data.
    # Before, this branch fired on EmptyMessage alone, which meant a caller
    # passing both -Data and -EmptyMessage silently lost their rows. The
    # combined guard lets the export always pass -EmptyMessage; V2 picks the
    # placeholder vs. real-table path based on whether there's anything to
    # render.
    if ($EmptyMessage -and (-not $Data -or @($Data).Count -eq 0)) {
        $sTabAttr = if ($Tab) { " data-tab='$Tab'" } else { "" }
        $sCtxAttr = if ($Context) { " data-context='$Context'" } else { "" }
        $sCatAttr = " data-category='$Title'"

        $sTempFile = [System.IO.Path]::GetTempFileName()
        $oWriter = [System.IO.StreamWriter]::new($sTempFile, $false, [System.Text.Encoding]::UTF8)
        try {
            $sDisplayTitle = if ($Context -and $Context -notin @("default", "panorama")) { "$Title &mdash; $Context" } else { $Title }
            $oWriter.WriteLine("<div class='section section-v2' id='$Id'$sTabAttr$sCtxAttr$sCatAttr>")
            $oWriter.WriteLine("<h3 class='section-title'>$sDisplayTitle <span class='badge' style='background:#888'>0</span> <span class='toggle'>&#9660;</span></h3>")
            $oWriter.WriteLine("<div class='section-content'><p style='padding:12px 16px;color:#888;font-style:italic;font-size:13px'>$([System.Web.HttpUtility]::HtmlEncode($EmptyMessage))</p></div>")
            $oWriter.WriteLine("</div>")
        } finally { $oWriter.Close() }
        return $sTempFile
    }

    if (-not $Data -or $Data.Count -eq 0) { return "" }

    # Sort. Three modes:
    #   1. -NoSort                  : caller-preserved order
    #   2. -SortProperty <array>    : multi-key sort with per-key
    #                                 direction (string = ASC,
    #                                 hashtable @{col=ASC|DESC} for
    #                                 explicit control)
    #   3. (default)                : ASC on -NameProperty
    if ($NoSort) {
        # Caller-preserved order
    } elseif ($SortProperty -and $SortProperty.Count -gt 0) {
        # Translate the mixed string/hashtable input to Sort-Object's
        # @{Expression=...; Descending=$bool} descriptor format so a
        # single Sort-Object call handles arbitrary multi-key orders.
        $aSortDescriptors = @()
        foreach ($oItem in $SortProperty) {
            if ($oItem -is [string]) {
                $aSortDescriptors += @{ Expression = $oItem; Descending = $false }
            } elseif ($oItem -is [System.Collections.IDictionary]) {
                foreach ($sKey in $oItem.Keys) {
                    $sDir  = [string]$oItem[$sKey]
                    $bDesc = ($sDir -match '^(?i)desc')
                    $aSortDescriptors += @{ Expression = $sKey; Descending = $bDesc }
                }
            }
        }
        if ($aSortDescriptors.Count -gt 0) {
            $Data = $Data | Sort-Object -Property $aSortDescriptors
        }
    } elseif ($Data[0].PSObject.Properties[$NameProperty] -and -not $Data[0].PSObject.Properties['#']) {
        $Data = $Data | Sort-Object -Property $NameProperty
    }

    # Helper: get property names
    function Get-ItemPropertyNames {
        Param($Item)
        if ($Item -is [System.Collections.IDictionary]) {
            return @($Item.Keys | Where-Object { $_ -ne 'AdditionalProperties' })
        }
        return @($Item.PSObject.Properties.Name)
    }

    # Helper: get property value. Comma-prefix on array/IEnumerable
    # returns defeats PowerShell's automatic enumeration of `return $x`
    # over the caller's pipeline, which otherwise turns a property
    # holding a 1-element array of strings into a bare String at the
    # caller. Single-element list columns (e.g. `machines = @('FRS001')`
    # on a software-installed row) used to fall into the string branch
    # of the cell type dispatch and render as plain text instead of
    # clickable chips. Scalars are returned as-is.
    function Get-ItemPropertyValue {
        Param($Item, [string]$PropertyName)
        if ($Item -is [System.Collections.IDictionary]) {
            $oVal = $Item[$PropertyName]
        } else {
            $oVal = $Item.$PropertyName
        }
        if ($oVal -is [array] -or (
            $oVal -is [System.Collections.IEnumerable] -and
            $oVal -isnot [string] -and
            $oVal -isnot [System.Collections.IDictionary]
        )) {
            return ,$oVal
        }
        return $oVal
    }

    # Detect columns
    $hAllProps = [ordered]@{}
    if ($DetectAllColumns) {
        foreach ($oItem in $Data) {
            foreach ($sPropName in (Get-ItemPropertyNames $oItem)) {
                if (-not $hAllProps.Contains($sPropName)) { $hAllProps[$sPropName] = $true }
            }
        }
    } else {
        foreach ($sPropName in (Get-ItemPropertyNames $Data[0])) {
            $hAllProps[$sPropName] = $true
        }
    }
    # Ensure VisibleCols are in the property list
    if ($VisibleCols) {
        foreach ($sCol in $VisibleCols) {
            if (-not $hAllProps.Contains($sCol)) { $hAllProps[$sCol] = $true }
        }
    }
    $aProps = @($hAllProps.Keys)

    # If VisibleCols specified, hide everything not in the list (merged with explicit HiddenCols)
    if ($VisibleCols) {
        $aAutoHidden = @($aProps | Where-Object { ($_ -notin $VisibleCols) -and ($_ -ne $NameProperty) -and ($_ -ne '#') })
        $HiddenCols = @($HiddenCols) + $aAutoHidden | Select-Object -Unique
    }

    # Order columns
    if ($ColumnOrder) {
        # ColumnOrder specifies the first columns; all others follow in their original order
        $aOrdered = @($ColumnOrder | Where-Object { $_ -in $aProps })
        $aRest = @($aProps | Where-Object { $_ -notin $ColumnOrder })
        $aProps = $aOrdered + $aRest
    } else {
        # Default: # first, then NameProperty, then rest (excluding metadata)
        $aExclude = @($NameProperty, "#", "@location", "@vsys", "@device-group")
        $aPrefix = @()
        if ($aProps -contains "#") { $aPrefix += "#" }
        if ($aProps -contains $NameProperty) { $aPrefix += $NameProperty }
        $aProps = $aPrefix + ($aProps | Where-Object { $_ -notin $aExclude })
    }

    # Normalize LinkableColumns: support string[] (unconditional) and hashtable (conditional)
    $hLinkDefs = @{}
    if ($LinkableColumns -is [hashtable]) {
        # @{ identityReference = "type=group" }
        foreach ($sKey in $LinkableColumns.Keys) {
            $hLinkDefs[$sKey] = $LinkableColumns[$sKey]  # "col=pattern"
        }
    } elseif ($LinkableColumns) {
        # string[]: unconditional
        foreach ($sKey in @($LinkableColumns)) { $hLinkDefs[$sKey] = $null }
    }

    # Build schema: array of column definitions
    $aSchema = @($aProps | ForEach-Object {
        $sCol = $_
        $sHeader = $sCol -replace "^@", ""
        $bHidden = ($sCol -in $HiddenCols -or $sHeader -in $HiddenCols)
        $bHtml   = ($sCol -in $HtmlColumns -or $sHeader -in $HtmlColumns)
        $bJson   = ($sCol -in $JsonColumns -or $sHeader -in $JsonColumns)
        $h = @{ col = $sCol; header = $sHeader; hidden = $bHidden; html = $bHtml; json = $bJson }
        if ($hLinkDefs.ContainsKey($sCol) -or $hLinkDefs.ContainsKey($sHeader)) {
            $sCondition = if ($hLinkDefs.ContainsKey($sCol)) { $hLinkDefs[$sCol] } else { $hLinkDefs[$sHeader] }
            if ($sCondition) {
                # Conditional: "col=pattern"
                $aParts = $sCondition -split '=', 2
                $h['lk'] = @{ col = $aParts[0]; pat = $aParts[1] }
            } else {
                # Unconditional
                $h['link'] = $true
            }
        }
        $h
    })

    # Compute schema hash for deduplication
    $sSchemaKey = ($aSchema | ForEach-Object { "$($_.col):$($_.hidden):$($_.html):$($_.json):$($_.link):$($_.lk.col):$($_.lk.pat)" }) -join "|"
    $sSchemaId = "schema_" + [System.BitConverter]::ToString(
        [System.Security.Cryptography.MD5]::Create().ComputeHash(
            [System.Text.Encoding]::UTF8.GetBytes($sSchemaKey)
        )
    ).Replace("-", "").Substring(0, 8).ToLower()

    # Build JSON rows
    $sTabAttr = if ($Tab) { " data-tab='$Tab'" } else { "" }
    $sCtxAttr = if ($Context) { " data-context='$Context'" } else { "" }
    $sCatAttr = " data-category='$Title'"

    $sTempFile = [System.IO.Path]::GetTempFileName()
    $oWriter = [System.IO.StreamWriter]::new($sTempFile, $false, [System.Text.Encoding]::UTF8)

    try {
        $oWriter.WriteLine("<div class='section section-v2' id='$Id'$sTabAttr$sCtxAttr$sCatAttr data-schema='$sSchemaId' data-name-prop='$NameProperty'>")
        $sDisplayTitle = if ($Context -and $Context -notin @("default", "panorama")) { "$Title &mdash; $Context" } else { $Title }
        $oWriter.WriteLine("<h3 class='section-title'>$sDisplayTitle <span class='badge'>$($Data.Count)</span> <div class='table-toolbar'><button class='btn-csv' data-table='$Id' title='CSV'>&#128190; CSV</button><button class='btn-cols' data-table='$Id' title='Columns'>&#9881; Columns</button></div><span class='toggle'>&#9660;</span></h3>")
        $oWriter.WriteLine("<div class='section-content'>")
        $oWriter.WriteLine("<div class='col-menu' id='colmenu_$Id'></div>")

        # Row filter checkboxes (predefined, toggle row visibility client-side)
        if ($RowFilters -and $RowFilters.Count -gt 0) {
            $oWriter.Write("<div class='section-row-filters'>")
            foreach ($hF in $RowFilters) {
                $sFLabel = [System.Web.HttpUtility]::HtmlEncode($hF.Label)
                $sFFlag = [System.Web.HttpUtility]::HtmlEncode("$($hF.HideFlag)")
                $sFChecked = if ($hF.Default) { ' checked' } else { '' }
                $oWriter.Write("<label class='row-filter'><input type='checkbox' class='row-filter-cb' data-hide-flag='$sFFlag'$sFChecked> $sFLabel</label>")
            }
            $oWriter.WriteLine("</div>")
        }

        $oWriter.WriteLine("<div class='table-container' id='table_$Id'></div>")

        # Write schema definition (will be deduplicated by JS)
        $sSchemaJson = ($aSchema | ForEach-Object {
            $h    = if ($_.hidden) { ',"h":1' } else { '' }
            $html = if ($_.html)   { ',"html":1' } else { '' }
            $json = if ($_.json)   { ',"json":1' } else { '' }
            $lk = if ($_.link) {
                ',"lk":1'
            } elseif ($_.lk) {
                ",`"lk`":{`"col`":`"$($_.lk.col)`",`"pat`":`"$($_.lk.pat)`"}"
            } else { '' }
            "{`"c`":`"$($_.col)`",`"l`":`"$($_.header)`"$h$html$json$lk}"
        }) -join ","
        $oWriter.WriteLine("<script type='application/json' class='section-schema' data-schema-id='$sSchemaId'>[" + $sSchemaJson.Replace('</', '<\/') + "]</script>")

        # Write data as JSON array, one row per line for readability
        $oWriter.WriteLine("<script type='application/json' class='section-data'>[")
        $bFirst = $true
        $iRowIndex = 0
        $iRowCount = $Data.Count
        $bShowProgress = $iRowCount -ge 100
        foreach ($oItem in $Data) {
            if (-not $bFirst) { $oWriter.WriteLine(",") }
            $bFirst = $false
            $iRowIndex++
            if ($bShowProgress -and ($iRowIndex % 50 -eq 0 -or $iRowIndex -eq $iRowCount)) {
                Write-Progress -Id 2 -Activity "Writing section: $Title" `
                    -Status "$iRowIndex / $iRowCount rows" `
                    -PercentComplete ([int]($iRowIndex / $iRowCount * 100))
            }

            # Build row flags
            $aFlags = @()
            if ($DisabledFlagProperty) {
                # PowerShell's -eq on a bool LHS coerces the RHS to bool, so
                # `$true -eq 'no'` evaluates to true (any non-empty string is
                # truthy). Type-check explicitly to avoid greying out rows
                # whose flag is the literal $true.
                $vFlag = Get-ItemPropertyValue $oItem $DisabledFlagProperty
                $bDisabled = $false
                if ($vFlag -is [bool]) {
                    $bDisabled = -not $vFlag
                } elseif ($vFlag -is [int] -or $vFlag -is [long] -or $vFlag -is [double]) {
                    $bDisabled = ($vFlag -eq 0)
                } elseif ($vFlag -is [string]) {
                    $bDisabled = $vFlag -match '^(no|false|disabled|0)$'
                }
                if ($bDisabled) { $aFlags += 'd' }
            } else {
                $vDisabled = Get-ItemPropertyValue $oItem 'disabled'
                $vEnabled  = Get-ItemPropertyValue $oItem 'enabled'
                $vStatus   = Get-ItemPropertyValue $oItem 'status'
                $vState    = Get-ItemPropertyValue $oItem 'state'
                $vAction   = Get-ItemPropertyValue $oItem 'action'
                if ($vDisabled -eq 'yes' -or $vDisabled -eq $true -or $vEnabled -eq $false `
                    -or ($vStatus -is [string] -and $vStatus -match 'Disabled') `
                    -or $vState -eq 'DISABLED' -or $vAction -eq 'Disabled') {
                    $aFlags += 'd'  # disabled
                }
            }
            # Detect inherited rows (PAN-OS: @loc or @location differs from Context)
            if ($Context -and $Context -notin @('default', 'panorama')) {
                $sItemLoc = Get-ItemPropertyValue $oItem '@loc'
                if (-not $sItemLoc) { $sItemLoc = Get-ItemPropertyValue $oItem '@location' }
                if ($sItemLoc -and $sItemLoc -ne $Context -and $sItemLoc -ne 'shared') {
                    $aFlags += 'i'  # inherited
                }
            }

            $sName = Get-ItemPropertyValue $oItem $NameProperty
            $sNameJson = if ($sName) { ConvertTo-Json -InputObject ([string]$sName) -Compress } else { 'null' }

            # Build cell values
            $aCells = @($aProps | ForEach-Object {
                $sColName = $_
                $oVal = Get-ItemPropertyValue $oItem $sColName
                if (($sColName -in $JsonColumns) -or (($sColName -replace '^@', '') -in $JsonColumns)) {
                    # Declared JSON column: serialize the raw structure and
                    # let the client render it as a clickable <code> -> JSON
                    # modal. Deterministic - no content-type guessing, so no
                    # risk to other reports' columns.
                    if ($null -eq $oVal) {
                        'null'
                    } else {
                        try {
                            $sJsonCell = ConvertTo-Json -InputObject $oVal -Depth 20 -Compress
                            '"' + $sJsonCell.Replace('\', '\\').Replace('"', '\"') + '"'
                        } catch {
                            ConvertTo-Json -InputObject ([string]$oVal) -Compress
                        }
                    }
                } elseif ($null -eq $oVal) {
                    'null'
                } elseif ($oVal -is [bool]) {
                    if ($oVal) { 'true' } else { 'false' }
                } elseif ($oVal -is [int] -or $oVal -is [long] -or $oVal -is [double]) {
                    "$oVal"
                } elseif ($oVal -is [datetime]) {
                    '"' + $oVal.ToString('yyyy-MM-dd HH:mm:ss') + '"'
                } elseif ($oVal -is [string]) {
                    # Mask passwords
                    if (-not $ShowPasswords -and ($PasswordPatterns | Where-Object { $_ -like "*$_*" })) {
                        # Only mask if the prop name matches
                        $sPropCheck = $_
                        $bMask = $PasswordPatterns | Where-Object { $sPropCheck -like "*$_*" }
                        if ($bMask) { '"[hidden]"' }
                        else { ConvertTo-Json -InputObject $oVal -Compress }
                    } else {
                        # ConvertTo-Json applies the full RFC string escape
                        # (control chars U+0000-U+001F included). The earlier
                        # manual Replace chain only handled \, ", \n, \r so a
                        # single tab / form-feed / null byte in an audit log
                        # description leaked through, broke the row's JSON, and
                        # JSON.parse failed silently on the client (the section
                        # rendered the header badge but the table-container
                        # stayed empty).
                        ConvertTo-Json -InputObject $oVal -Compress
                    }
                } else {
                    # Complex objects: auto-resolve nested structures

                    # Helper: recursively simplify an object to a displayable value
                    # Returns: string, array of strings, or ordered hashtable
                    function Resolve-ComplexValue {
                        # Depth 10 keeps deeply nested payloads
                        # (Qualys CA configuration profiles, SCCM
                        # collection rules, ...) traversable so the
                        # client can decide whether to render KEY: VAL
                        # or a JSON modal. The recursion still hits
                        # the "return $Val" fallback when reaching the
                        # cap, so cycle-free inputs are safe.
                        Param($Val, [int]$Depth = 10)
                        if ($null -eq $Val) { return $null }
                        if ($Val -is [string] -or $Val -is [bool] -or $Val -is [int] -or $Val -is [long] -or $Val -is [double]) { return $Val }
                        if ($Depth -le 0) { return "$Val" }

                        # Dictionary -> pass through as-is (serialized to JSON by caller)
                        if ($Val -is [System.Collections.IDictionary]) { return $Val }

                        # Array/enumerable of items (excluding dictionaries)
                        if ($Val -is [array] -or ($Val -is [System.Collections.IEnumerable] -and $Val -isnot [string] -and $Val -isnot [System.Collections.IDictionary])) {
                            $aResItems = @($Val | ForEach-Object { Resolve-ComplexValue $_ ($Depth - 1) })
                            return ,$aResItems
                        }

                        # Object with properties
                        $aProps2 = @($Val.PSObject.Properties | Where-Object { $_.Name -notin @('Management','ManagementInfo') })
                        if ($aProps2.Count -eq 0) { return "$Val" }

                        # Explicit ListProperties match
                        if ($ListProperties) {
                            foreach ($sLP in $ListProperties) {
                                $oMatch = $aProps2 | Where-Object { $_.Name -eq $sLP }
                                if ($oMatch) {
                                    $aResItems = @(@($oMatch.Value) | ForEach-Object { Resolve-ComplexValue $_ ($Depth - 1) })
                                    return ,$aResItems
                                }
                            }
                        }

                        # Object with .name/.Name -> linkable reference
                        $oPropName = $aProps2 | Where-Object { $_.Name -eq 'name' -or $_.Name -eq 'Name' } | Select-Object -First 1
                        if ($oPropName -and $oPropName.Value -is [string]) { return $oPropName.Value }

                        # Single property that is an array -> unwrap (e.g. { member: [...] }, { entry: [...] })
                        if ($aProps2.Count -eq 1 -and ($aProps2[0].Value -is [array] -or $aProps2[0].Value -is [System.Collections.IEnumerable])) {
                            $aResItems = @(@($aProps2[0].Value) | ForEach-Object { Resolve-ComplexValue $_ ($Depth - 1) })
                            return ,$aResItems
                        }

                        # Single property that is a scalar -> unwrap (e.g. { port: "443" })
                        if ($aProps2.Count -eq 1 -and ($aProps2[0].Value -is [string] -or $aProps2[0].Value -is [int])) {
                            return "$($aProps2[0].Name): $($aProps2[0].Value)"
                        }

                        # Single property that is a complex object -> descend (e.g. { udp: { port: "1024-65535" } })
                        if ($aProps2.Count -eq 1) {
                            $sChildResult = Resolve-ComplexValue $aProps2[0].Value ($Depth - 1)
                            if ($sChildResult -is [string]) { return "$($aProps2[0].Name): $sChildResult" }
                            return $sChildResult
                        }

                        # Multiple properties -> structured hashtable
                        # Array of scalars get joined for readability ("GUI, API"),
                        # but arrays of objects / dictionaries stay arrays so the
                        # outer JSON serializer renders the actual structure
                        # instead of "System.Collections.Specialized.OrderedDictionary"
                        # ToString garbage.
                        $hResult = [ordered]@{}
                        foreach ($oP in $aProps2) {
                            $oResolved = Resolve-ComplexValue $oP.Value ($Depth - 1)
                            if ($oResolved -is [array]) {
                                $bScalars = $true
                                foreach ($oItem in $oResolved) {
                                    if ($null -eq $oItem) { continue }
                                    if (-not ($oItem -is [string] -or $oItem -is [bool] -or $oItem -is [int] -or $oItem -is [long] -or $oItem -is [double])) {
                                        $bScalars = $false; break
                                    }
                                }
                                if ($bScalars) {
                                    $hResult[$oP.Name] = ($oResolved | ForEach-Object { "$_" }) -join ', '
                                } else {
                                    $hResult[$oP.Name] = $oResolved
                                }
                            } else {
                                $hResult[$oP.Name] = $oResolved
                            }
                        }
                        return $hResult
                    }

                    # Promote single object with .name to array (PS 5.1 unwraps 1-element arrays stored in PSCustomObject properties)
                    if (($oVal -is [PSCustomObject] -or $oVal -is [hashtable]) -and
                        ($oVal.PSObject.Properties | Where-Object { $_.Name -eq 'name' -or $_.Name -eq 'Name' })) {
                        $oVal = ,@($oVal)
                    }

                    # Determine the original array intent BEFORE
                    # Resolve-ComplexValue collapses everything to
                    # strings. Two distinct caller patterns:
                    #   1. Navigable list - caller wraps items as
                    #      hashtables / PSCustomObjects carrying a
                    #      .name property; we render those as
                    #      clickable obj-link chips so the auditor
                    #      can jump to the referenced row.
                    #   2. Plain string list - caller passes raw
                    #      scalars (IPs, ports, domains, ...); we
                    #      render those as comma-joined plain text
                    #      so empty clicks don't mislead the user
                    #      and long lists don't pollute the layout.
                    $bArrayOfScalars = $false
                    if ($oVal -is [array] -or ($oVal -is [System.Collections.IEnumerable] -and $oVal -isnot [string] -and $oVal -isnot [System.Collections.IDictionary])) {
                        $bArrayOfScalars = $true
                        foreach ($itm in $oVal) {
                            if ($null -eq $itm) { continue }
                            if (-not ($itm -is [string] -or $itm -is [int] -or $itm -is [long] -or $itm -is [double] -or $itm -is [bool])) {
                                $bArrayOfScalars = $false; break
                            }
                        }
                        # Empty array is neither - skip the marker.
                        if (@($oVal).Count -eq 0) { $bArrayOfScalars = $false }
                    }

                    $oResolved = Resolve-ComplexValue $oVal

                    # A 1-element array whose sole item is a dictionary is
                    # not a name-chip list - it's a single structured value
                    # that CP wrapped in an array (log *_attr fields carry
                    # one ordered dict per cell). Left as an array it hits
                    # the chip branch below, where "$_" on a dictionary
                    # yields its type name - the literal
                    # "System.Collections.Specialized.OrderedDictionary"
                    # seen in those cells. Unwrap so it flows through the
                    # IDictionary branch and renders as the same visual
                    # KEY: VAL block as network-security-blades et al.
                    if ($oResolved -is [array] -and @($oResolved).Count -eq 1 -and
                        $oResolved[0] -is [System.Collections.IDictionary]) {
                        $oResolved = $oResolved[0]
                    }

                    if ($oResolved -is [array]) {
                        # Backslash escape MUST happen before the
                        # quote escape: cells embedding DOMAIN\user
                        # tokens otherwise emit invalid JSON
                        # ("AU\wetherab" -> the \w is not a valid
                        # JSON escape) and the client-side parser
                        # falls back to plain-text rendering, leaking
                        # raw [{"name":"..."}] strings into the cell.
                        if ($oResolved.Count -eq 0) {
                            # Empty array column (machine with no
                            # primary user, user with no primary
                            # device, ...). Emit JSON null so the
                            # cell renders blank like any other
                            # null-valued cell - the "[]" literal
                            # would otherwise show as a clickable
                            # empty-bracket chip on the client side.
                            'null'
                        } elseif ($bArrayOfScalars) {
                            # Plain JSON array of strings - the
                            # client-side renderer joins it with
                            # ", " and shows it as static text
                            # (no chip, no obj-link, no modal).
                            $sJson = ConvertTo-Json -InputObject @($oResolved | ForEach-Object { "$_" }) -Compress
                            '"' + $sJson.Replace('\','\\').Replace('"','\"') + '"'
                        } else {
                            # Non-scalar array, two shapes:
                            #   a) items resolved to plain strings (object
                            #      names - Resolve-ComplexValue extracts the
                            #      .name of named objects) -> obj-link chips.
                            #   b) items are dictionaries Resolve left
                            #      structured (PAN-OS routing-table entries,
                            #      ...) -> emit the REAL structures. "$_" on
                            #      a dictionary only yields its type name -
                            #      the literal
                            #      "System.Collections.Specialized.OrderedDictionary"
                            #      that leaked into those cells. Safe
                            #      fallback: it only changes arrays that today
                            #      render as that type-name garbage.
                            # NB: iterate with a DISTINCT variable, not
                            # $oItem. This runs inside the $aProps |
                            # ForEach-Object cell loop, whose scriptblock
                            # scope is shared across every column of the row.
                            # A `foreach ($oItem ...)` here would overwrite
                            # the row object ($oItem) with the last array
                            # element, so the NEXT column would read its
                            # value off that element and come back null.
                            $bAllStrings = $true
                            foreach ($oElem in $oResolved) {
                                if ($null -ne $oElem -and $oElem -isnot [string]) { $bAllStrings = $false; break }
                            }
                            if ($bAllStrings) {
                                $aNameObjs = @($oResolved | ForEach-Object { @{ name = "$_" } })
                                $sJson = if ($aNameObjs.Count -eq 1) {
                                    '[' + ($aNameObjs[0] | ConvertTo-Json -Compress) + ']'
                                } else {
                                    $aNameObjs | ConvertTo-Json -Depth 1 -Compress
                                }
                            } elseif (@($oResolved).Count -eq 1) {
                                # A single structured element is emitted as a
                                # BARE object, not a 1-element array - so the
                                # client renders it as a visual KEY: VAL block
                                # (or a code chip if it is itself nested),
                                # never forced into a JSON/array column. This
                                # mirrors PowerShell's own single-element
                                # unwrapping.
                                $sJson = ConvertTo-Json -InputObject $oResolved[0] -Depth 10 -Compress
                            } else {
                                # Genuine multi-element structured array
                                # (route tables, ...): build the JSON array
                                # element by element (piping straight to
                                # ConvertTo-Json would unwrap it) so the
                                # client shows a truncated, clickable <code>
                                # -> JSON modal.
                                $aElems = @($oResolved | ForEach-Object { ConvertTo-Json -InputObject $_ -Depth 10 -Compress })
                                $sJson = '[' + ($aElems -join ',') + ']'
                            }
                            '"' + $sJson.Replace('\','\\').Replace('"','\"') + '"'
                        }
                    } elseif ($oResolved -is [System.Collections.IDictionary]) {
                        # Hashtable -> structured display. Depth 10
                        # keeps the entire payload available for the
                        # client-side renderer; flat hashtables still
                        # render as KEY: VAL pairs, hashtables that
                        # contain nested objects render as <code> with
                        # a JSON modal on click.
                        try {
                            $sJson = $oResolved | ConvertTo-Json -Depth 10 -Compress
                            '"' + $sJson.Replace('\','\\').Replace('"','\"') + '"'
                        } catch {
                            '"' + ([string]$oResolved).Replace('\','\\').Replace('"','\"') + '"'
                        }
                    } elseif ($oResolved -is [string]) {
                        # ConvertTo-Json applies the full RFC string escape:
                        # quote / reverse solidus / control chars U+0000-U+001F
                        # all get the right \uXXXX or short-form escape. The
                        # earlier manual Replace chain only covered \, ", \n,
                        # \r - leaving raw tabs, form feeds, and other
                        # control bytes that break JSON.parse on the client.
                        ConvertTo-Json -InputObject $oResolved -Compress
                    } else {
                        ConvertTo-Json -InputObject ([string]$oResolved) -Compress
                    }
                }
            })

            $sFlagsJson = if ($aFlags.Count -gt 0) { ',"f":"' + ($aFlags -join '') + '"' } else { '' }
            # Escape `</` to `<\/` (legal JSON) so a value carrying `</script>`,
            # `</span>`, or any other closing tag doesn't prematurely terminate
            # the host <script type='application/json'> element. Without this,
            # 1000-row audit logs whose user-agents / descriptions contain `</`
            # break the JSON.parse on the client and the section badge shows the
            # row count but the table never renders.
            $sRowJson = "{`"n`":$sNameJson,`"r`":[" + ($aCells -join ",") + "]$sFlagsJson}"
            $oWriter.Write($sRowJson.Replace('</', '<\/'))
        }
        $oWriter.WriteLine("]</script>")
        if ($bShowProgress) { Write-Progress -Id 2 -Activity "Writing section: $Title" -Completed }

        $oWriter.WriteLine("</div>")
        if ($Legend) {
            $oWriter.WriteLine("<div style='padding: 6px 16px; font-size: 11px; color: #888; border-top: 1px solid #eee; background: #fafafa; font-family: monospace;'>$Legend</div>")
        }
        $oWriter.WriteLine("</div>")
    } finally {
        $oWriter.Close()
    }

    return $sTempFile
}
