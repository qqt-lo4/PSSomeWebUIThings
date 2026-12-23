function Resolve-HTMLPropertyValue {
    <#
    .SYNOPSIS
        Converts a PowerShell property value into an HTML string for table display.

    .DESCRIPTION
        Handles strings, numbers, booleans, nested objects (rendered as clickable JSON),
        arrays with .member or .name properties (rendered as clickable links), and
        password masking.

    .PARAMETER Value
        The value to convert.

    .PARAMETER PropName
        The name of the property (used for linkable and password detection).

    .PARAMETER LinkableProps
        Property names whose string values should be rendered as clickable object links.
        Default: log-setting, schedule, tag, group.

    .PARAMETER PasswordPatterns
        Patterns to match for password masking. If PropName matches any of these,
        the value is replaced with "[password hidden]".

    .PARAMETER ShowPasswords
        If true, passwords are shown as-is (encrypted API values).

    .OUTPUTS
        [string] HTML-encoded string ready for table cell insertion.
    #>
    Param(
        $Value,

        [string]$PropName = "",

        [string[]]$LinkableProps = @('log-setting', 'schedule', 'tag', 'group'),

        [string[]]$PasswordPatterns = @('password', 'secret', 'passphrase', 'community', 'pre-shared'),

        [switch]$ShowPasswords
    )

    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

    if ($null -eq $Value) { return "" }

    # Password masking
    if (-not $ShowPasswords) {
        foreach ($sPattern in $PasswordPatterns) {
            if ($PropName -match $sPattern) { return "<em>[password hidden]</em>" }
        }
    }

    # Simple string
    if ($Value -is [string]) {
        $sEncoded = [System.Web.HttpUtility]::HtmlEncode($Value)
        if ($Value -ne "" -and $PropName -in $LinkableProps) {
            return "<a href=`"#`" class=`"obj-link`" data-name=`"$sEncoded`">$sEncoded</a>"
        }
        return $sEncoded
    }

    # Primitives
    if ($Value -is [bool]) { return $Value.ToString() }
    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double]) { return $Value.ToString() }
    if ($Value -is [DateTime]) { return $Value.ToString('yyyy-MM-dd HH:mm:ss') }

    # Structured data: ordered hashtable or hashtable -> render as labeled blocks
    # Must be checked BEFORE .member / .name / IEnumerable tests since IDictionary implements all of these
    if ($Value -is [System.Collections.IDictionary]) {
        $aBlocks = @()
        foreach ($sKey in $Value.Keys) {
            $oVal = $Value[$sKey]
            # Rendu récursif : les tableaux d'objets avec .name deviendront des liens cliquables
            $sRendered = Resolve-HTMLPropertyValue -Value $oVal -PropName $sKey `
                -LinkableProps $LinkableProps -PasswordPatterns $PasswordPatterns -ShowPasswords:$ShowPasswords
            if ($sKey -and $sKey -ne '') {
                $sLabel = [System.Web.HttpUtility]::HtmlEncode($sKey)
                $aBlocks += "<span class='crit-label'>$sLabel</span> $sRendered"
            } else {
                $aBlocks += $sRendered
            }
        }
        return ($aBlocks -join '<div class="crit-sep"></div>')
    }

    # Object with .member array (Check Point groups, PAN-OS source/destination)
    # Vérifier que c'est un objet unique avec une vraie propriété .member (pas du member enumeration sur un tableau)
    if ($Value -isnot [array] -and $Value.PSObject.Properties['member']) {
        $aMembers = @($Value.member)
        $aLinks = foreach ($sMember in $aMembers) {
            if ($null -eq $sMember) { continue }
            if ($sMember -is [string]) {
                $sEncoded = [System.Web.HttpUtility]::HtmlEncode($sMember)
                "<a href=`"#`" class=`"obj-link`" data-name=`"$sEncoded`">$sEncoded</a>"
            } elseif ($sMember.name) {
                $sEncoded = [System.Web.HttpUtility]::HtmlEncode($sMember.name)
                "<a href=`"#`" class=`"obj-link`" data-name=`"$sEncoded`">$sEncoded</a>"
            } elseif ($sMember.ToString()) {
                [System.Web.HttpUtility]::HtmlEncode($sMember.ToString())
            }
        }
        return ($aLinks -join ", ")
    }

    # Object with .name property (Check Point object reference)
    if ($Value.name -and $Value.name -is [string]) {
        $sEncoded = [System.Web.HttpUtility]::HtmlEncode($Value.name)
        return "<a href=`"#`" class=`"obj-link`" data-name=`"$sEncoded`">$sEncoded</a>"
    }

    # Array of objects with .name
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) {
        $aItems = @($Value)
        if ($aItems.Count -gt 0 -and $aItems[0].name) {
            $aLinks = foreach ($oItem in $aItems) {
                $sEncoded = [System.Web.HttpUtility]::HtmlEncode($oItem.name)
                "<a href=`"#`" class=`"obj-link`" data-name=`"$sEncoded`">$sEncoded</a>"
            }
            return ($aLinks -join ", ")
        }
        # Plain array
        if ($aItems.Count -gt 0) {
            return [System.Web.HttpUtility]::HtmlEncode(($aItems -join ", "))
        }
        return ""
    }

    # Nested object: show as compact JSON (clickable for modal)
    try {
        $sJson = $Value | ConvertTo-Json -Depth 3 -Compress
        $sEncJson = [System.Web.HttpUtility]::HtmlEncode($sJson)
        if ($sJson.Length -gt 240) {
            $sTruncated = [System.Web.HttpUtility]::HtmlEncode($sJson.Substring(0, 200)) + "..."
            return "<code title='Click to view full JSON' data-full='" + $sEncJson.Replace("'", "&#39;") + "'>" + $sTruncated + "</code>"
        }
        return "<code>" + $sEncJson + "</code>"
    } catch {
        return [System.Web.HttpUtility]::HtmlEncode($Value.ToString())
    }
}
