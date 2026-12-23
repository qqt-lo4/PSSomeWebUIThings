function ConvertTo-HTMLSection {
    <#
    .SYNOPSIS
        Converts an array of objects into an HTML collapsible section with a styled table.

    .DESCRIPTION
        Generates a complete HTML section block containing a collapsible header with badge,
        CSV export button, Columns manager button, and a data table with sortable/filterable
        columns, resize handles, and drag-and-drop column reordering.

        Supports: hidden columns by default, visible columns guarantee, disabled row styling,
        inherited row styling, clickable object references, password masking, and rule numbering.

    .PARAMETER Title
        The display title of the section.

    .PARAMETER Id
        Unique HTML id for the section (used for table_Id, colmenu_Id).

    .PARAMETER Data
        Array of PSObjects to display in the table.

    .PARAMETER Tab
        The tab name this section belongs to (e.g. "policies", "objects").

    .PARAMETER Context
        The context/filter group (e.g. device group name, policy package name).

    .PARAMETER VisibleCols
        Column names that must appear even if not present on the first object.

    .PARAMETER HiddenCols
        Column names to hide by default. Default: uid, disabled, domain, type, creator, last-modifier.

    .PARAMETER NameProperty
        The property used as the object name. Default: "name".
        Set to "@name" for PAN-OS objects.

    .PARAMETER LinkableProps
        Property names whose string values should be rendered as clickable links.

    .PARAMETER PasswordPatterns
        Patterns for password field detection.

    .PARAMETER ShowPasswords
        If true, passwords are shown as-is.

    .OUTPUTS
        [string] HTML string for the section.
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)]
        [string]$Title,

        [Parameter(Mandatory)]
        [string]$Id,

        [Parameter(Mandatory)]
        [array]$Data,

        [string]$Tab,

        [string]$Context,

        [string]$Legend,

        [string[]]$VisibleCols,

        [string[]]$HiddenCols = @("uid", "disabled", "domain", "type", "creator", "last-modifier"),

        [string]$NameProperty = "name",

        [string[]]$LinkableProps = @('log-setting', 'schedule', 'tag', 'group'),

        [string[]]$PasswordPatterns = @('password', 'secret', 'passphrase', 'community', 'pre-shared'),

        [switch]$ShowPasswords,

        [string]$SortProperty,

        [switch]$DetectAllColumns
    )

    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

    if (-not $Data -or $Data.Count -eq 0) { return "" }

    # Sort: explicit SortProperty, or by NameProperty (except rules with # column)
    if ($SortProperty -and $Data[0].PSObject.Properties[$SortProperty]) {
        $Data = $Data | Sort-Object $SortProperty
    } elseif ($Data[0].PSObject.Properties[$NameProperty] -and -not $Data[0].PSObject.Properties['#']) {
        $Data = $Data | Sort-Object $NameProperty
    }

    # Helper: get property/key names from an object (supports PSCustomObject and IDictionary)
    function Get-ItemPropertyNames {
        Param($Item)
        if ($Item -is [System.Collections.IDictionary]) {
            return @($Item.Keys | Where-Object { $_ -ne 'AdditionalProperties' })
        }
        return @($Item.PSObject.Properties.Name)
    }

    # Helper: get property/key value from an object (supports PSCustomObject and IDictionary)
    function Get-ItemPropertyValue {
        Param($Item, [string]$PropertyName)
        if ($Item -is [System.Collections.IDictionary]) {
            return $Item[$PropertyName]
        }
        return $Item.$PropertyName
    }

    # Get property names: first object only, or all objects if DetectAllColumns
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
    if ($VisibleCols) {
        foreach ($sCol in $VisibleCols) {
            if (-not $hAllProps.Contains($sCol)) { $hAllProps[$sCol] = $true }
        }
    }
    $aProps = @($hAllProps.Keys)

    # Put # first, then name property, exclude location metadata
    $aExclude = @($NameProperty, "#", "@location", "@vsys", "@device-group")
    $aPrefix = @()
    if ($aProps -contains "#")             { $aPrefix += "#" }
    if ($aProps -contains $NameProperty)   { $aPrefix += $NameProperty }
    $aProps = $aPrefix + ($aProps | Where-Object { $_ -notin $aExclude })

    $sTabAttr = if ($Tab) { " data-tab='$Tab'" } else { "" }
    $sCtxAttr = if ($Context) { " data-context='$Context'" } else { "" }
    $sCatAttr = " data-category='$Title'"

    # Write to a temp file via StreamWriter to avoid StringBuilder memory issues
    $sTempFile = [System.IO.Path]::GetTempFileName()
    $oWriter = [System.IO.StreamWriter]::new($sTempFile, $false, [System.Text.Encoding]::UTF8)

    try {
        $oWriter.WriteLine("<div class='section' id='$Id'$sTabAttr$sCtxAttr$sCatAttr>")
        $sDisplayTitle = if ($Context -and $Context -notin @("default", "panorama")) { "$Title &mdash; $Context" } else { $Title }
        $oWriter.WriteLine("<h3 class='section-title'>$sDisplayTitle <span class='badge'>$($Data.Count)</span> <div class='table-toolbar'><button class='btn-csv' data-table='$Id' title='CSV'>&#128190; CSV</button><button class='btn-cols' data-table='$Id' title='Columns'>&#9881; Columns</button></div><span class='toggle'>&#9660;</span></h3>")
        $oWriter.WriteLine("<div class='section-content'>")
        $oWriter.WriteLine("<div class='col-menu' id='colmenu_$Id'></div>")
        $oWriter.WriteLine("<table id='table_$Id'>")
        $oWriter.WriteLine("<thead><tr>")

        foreach ($sProp in $aProps) {
            $sHeader = $sProp -replace "^@", ""
            $bColHidden = ($sProp -in $HiddenCols -or $sHeader -in $HiddenCols)
            if ($bColHidden) {
                $oWriter.WriteLine("<th draggable='true' data-col='$sProp' style='display:none'>$sHeader<button class='col-filter-btn' title='Filter'>&#9662;</button><span class='col-resize'></span></th>")
            } else {
                $oWriter.WriteLine("<th draggable='true' data-col='$sProp'>$sHeader<button class='col-filter-btn' title='Filter'>&#9662;</button><span class='col-resize'></span></th>")
            }
        }
        $oWriter.WriteLine("</tr></thead>")
        $oWriter.WriteLine("<tbody>")

        # Track hidden column indices
        $aHiddenIndices = @()
        for ($i = 0; $i -lt $aProps.Count; $i++) {
            $sP = $aProps[$i]
            $sH = $sP -replace "^@", ""
            if ($sP -in $HiddenCols -or $sH -in $HiddenCols) { $aHiddenIndices += $i }
        }

        foreach ($oItem in $Data) {
            $sNameAttr = ""
            $sItemName = Get-ItemPropertyValue $oItem $NameProperty
            if ($sItemName) {
                $sEncodedName = [System.Web.HttpUtility]::HtmlEncode("$sItemName")
                $sNameAttr = " data-name='$sEncodedName'"
            }

            # Build CSS classes
            $aRowClasses = @()
            $vDisabled = Get-ItemPropertyValue $oItem 'disabled'
            $vEnabled  = Get-ItemPropertyValue $oItem 'enabled'
            $vStatus   = Get-ItemPropertyValue $oItem 'status'
            $vState    = Get-ItemPropertyValue $oItem 'state'
            $vAction   = Get-ItemPropertyValue $oItem 'action'
            if ($vDisabled -eq 'yes' -or $vDisabled -eq $true -or $vEnabled -eq $false `
                -or ($vStatus -is [string] -and $vStatus -match 'Disabled') `
                -or $vState -eq 'DISABLED' -or $vAction -eq 'Disabled') {
                $aRowClasses += 'disabled-rule'
            }
            $sItemOrigin = if (Get-ItemPropertyValue $oItem '@loc') { Get-ItemPropertyValue $oItem '@loc' }
                           elseif ((Get-ItemPropertyValue $oItem '@location') -eq 'shared') { 'shared' }
                           elseif (Get-ItemPropertyValue $oItem '@template') { Get-ItemPropertyValue $oItem '@template' }
                           else { "" }
            if ($Context -and $sItemOrigin -and $sItemOrigin -ne $Context) { $aRowClasses += 'inherited-row' }

            $sClassAttr = if ($aRowClasses.Count -gt 0) { " class='$($aRowClasses -join ' ')'" } else { "" }
            $oWriter.Write("<tr$sNameAttr$sClassAttr>")

            $iCol = 0
            foreach ($sProp in $aProps) {
                $oVal = Get-ItemPropertyValue $oItem $sProp
                $sValue = Resolve-HTMLPropertyValue -Value $oVal -PropName $sProp `
                    -LinkableProps $LinkableProps -PasswordPatterns $PasswordPatterns -ShowPasswords:$ShowPasswords
                if ($null -eq $sValue) { $sValue = "" }
                $sValue = [string]$sValue

                # Check for negation: if a companion "{prop}-negate" property is true, prefix with visual marker
                $sNegateProp = "$sProp-negate"
                $negateVal = Get-ItemPropertyValue $oItem $sNegateProp
                if ($null -ne $negateVal) {
                    if ($negateVal -eq $true -or $negateVal -eq 'true' -or $negateVal -eq 'True') {
                        $sValue = "<span class='negate-marker' title='Negated: matches everything EXCEPT these objects'>&#10060;</span> " + $sValue
                    }
                }

                $bHidden = ($aHiddenIndices.Count -gt 0 -and $iCol -in $aHiddenIndices)
                if ($bHidden) {
                    $oWriter.Write("<td style='display:none'>" + $sValue + "</td>")
                } else {
                    $oWriter.Write("<td>" + $sValue + "</td>")
                }
                $iCol++
            }
            $oWriter.WriteLine("</tr>")
        }

        $oWriter.WriteLine("</tbody></table>")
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
