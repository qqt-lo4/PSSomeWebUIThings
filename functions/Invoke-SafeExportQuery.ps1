function Invoke-SafeExportQuery {
    <#
    .SYNOPSIS
        Executes a function call with error handling, returning an array result.

    .DESCRIPTION
        Wraps a function call in a try/catch, writes a warning on failure,
        and always returns an array (even for single results or errors).
        Designed for export functions that collect data from multiple sources.

    .PARAMETER Title
        Description of the query for progress/warning messages.

    .PARAMETER FunctionName
        The function to call.

    .PARAMETER Params
        Hashtable of parameters to splat to the function.

    .PARAMETER CallerName
        Name of the calling export function for warning messages.
        Default: "Export".

    .PARAMETER CollectionProperty
        If the result is a single object with this property containing the actual collection,
        extract and return that property instead. Useful for APIs that return pagination
        wrappers like @{objects=@(...); from=1; to=50; total=100}.
        Default: "" (auto-detect common properties: objects, packages, rulebase, access-layers).

    .OUTPUTS
        [array] Always returns an array (empty on error).
    #>
    Param(
        [Parameter(Mandatory)]
        [string]$Title,

        [Parameter(Mandatory)]
        [string]$FunctionName,

        [hashtable]$Params = @{},

        [string]$CallerName = "Export",

        [string]$CollectionProperty = ""
    )

    try {
        Write-Progress -Activity $CallerName -Status "Querying: $Title..."
        $result = & $FunctionName @Params

        # Unwrap pagination envelope if detected
        if ($result -and -not ($result -is [array])) {
            $aAutoProps = @("objects", "packages", "rulebase", "access-layers", "members")
            $sProp = $CollectionProperty
            if (-not $sProp) {
                foreach ($sCandidate in $aAutoProps) {
                    if ($result.PSObject.Properties[$sCandidate]) {
                        $sProp = $sCandidate
                        break
                    }
                }
            }
            if ($sProp -and $result.PSObject.Properties[$sProp]) {
                $result = $result.$sProp
            }
        }

        return @($result | Where-Object { $_ })
    } catch {
        Write-Warning "${CallerName}: $Title - $_"
        return @()
    }
}
