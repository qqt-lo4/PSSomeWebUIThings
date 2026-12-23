function ConvertTo-HTMLDetailSection {
    <#
    .SYNOPSIS
        Emits a free-form HTML section (header + tables + code
        blocks) compatible with New-HTMLReport.

    .DESCRIPTION
        ConvertTo-HTMLSectionV2 is the right tool when the section
        is one dataset rendered as one client-side table. This
        helper covers the OTHER common case: a section that mixes
        a metadata header, one or more small sub-tables, and one
        or more embedded code / script bodies (PowerShell, SQL,
        config snippets...). Use it when the audit needs to show
        the *proof* behind a check inline, not just a row in a
        table.

        Blocks are declarative. Each block is a hashtable with a
        Type key picking one of:

          header  : list of key/value rows shown in a tinted
                    rectangle at the top
              Items : @( @{Label='X'; Value='Y'}, ... )

          table   : compact sub-table with column headers and rows
              Title   : optional H4 above the table
              Headers : @('A','B','C')
              Rows    : @( @('1','2','3'), ... )

          code    : collapsible <pre><code> block. Body is HTML-
                    encoded internally so callers pass raw script
                    text.
              Title  : summary label (e.g. 'Discovery script')
              Language: optional, shown as a hint next to Title
              Body   : raw text content
              Open   : [bool] expanded by default (default $false)
              Accent : 'primary' (default purple) | 'warn' (amber)
                       | 'danger' (red) - tints the summary and
                       the <pre> border. Use 'danger' for
                       remediation scripts so the eye finds them.

          text    : free paragraph (HTML-encoded). Useful for
                    captions, notes, schema legends.
              Title : optional H4 above the paragraph
              Body  : raw text content

          kv      : compact sub-block of key/value rows. Unlike the
                    top "header" block this one is meant to be
                    repeated mid-section (e.g. one per Setting) and
                    carries no tinted background.
              Title : optional H4 above the list
              Items : @( @{Label='X'; Value='Y'}, ... )

        All input strings are HTML-encoded by the helper. Block
        types not recognised are skipped with a warning.

    .PARAMETER Title
        Section title (rendered in the H3 and used as the
        data-category attribute that drives the sidebar entry).

    .PARAMETER Id
        Unique HTML id for the section.

    .PARAMETER Tab
        Tab the section belongs to.

    .PARAMETER Context
        Optional filter context attribute, mirrored from
        ConvertTo-HTMLSectionV2.

    .PARAMETER Blocks
        Ordered list of block hashtables to render under the
        section title.

    .PARAMETER BadgeCount
        Override for the badge number. When omitted, the badge
        shows the count of code + table blocks (or the table row
        total when no code blocks are present).

    .OUTPUTS
        [string] Path to the temp file containing the section
        HTML.

    .EXAMPLE
        ConvertTo-HTMLDetailSection -Title 'Check: free disk space' `
            -Id 'sec_42' -Tab 'ci-detail' -Blocks @(
                @{ Type='header'; Items=@(
                    @{ Label='Severity'; Value='Critical' }
                    @{ Label='Runs every'; Value='1 day' }
                )}
                @{ Type='code'; Title='Discovery script'; Language='PowerShell';
                   Body=$discoveryScript; Accent='primary' }
                @{ Type='code'; Title='Remediation script'; Language='PowerShell';
                   Body=$remediationScript; Accent='danger'; Open=$true }
            )

    .NOTES
        Author  : Loic Ade
        Version : 1.1.0

        1.1.0 (2026-06-02, Loic Ade) - Add 'kv' block type for
                             compact mid-section key/value lists
                             (a 'header' without the tinted
                             background, repeatable). Layout fixes:
                             tables now sit inside an
                             overflow-x:auto wrapper so long
                             SettingRef UUIDs scroll horizontally
                             instead of overflowing the section;
                             padding-bottom on .section-content
                             gives the last child room to breathe.
                             Language slug on <code> for the
                             report's PowerShell syntax highlighter.

        1.0.0 (2026-06-01, Loic Ade) - Initial version. Generic
                             counterpart to ConvertTo-HTMLSectionV2
                             for sections that mix metadata, small
                             sub-tables and embedded code blocks
                             (audit proof for compliance checks,
                             remediation scripts, config snippets,
                             session transcripts, ...).
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)] [string]$Title,
        [Parameter(Mandatory)] [string]$Id,
        [string]$Tab,
        [string]$Context,
        [hashtable[]]$Blocks = @(),
        [Nullable[int]]$BadgeCount
    )

    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

    # Local HtmlEncode tolerant to $null.
    $fnEnc = {
        Param($v)
        if ($null -eq $v) { return '' }
        return [System.Web.HttpUtility]::HtmlEncode([string]$v)
    }

    # Map of accent -> (summary color, pre border color).
    $hAccent = @{
        'primary' = @{ Color = '#7b1fa2'; Border = '#e0e0e0' }
        'warn'    = @{ Color = '#e65100'; Border = '#ffe0b2' }
        'danger'  = @{ Color = '#c62828'; Border = '#ffcdd2' }
    }

    # Compute badge: caller override, else code+table count, else
    # zero (empty header-only sections still render with badge 0).
    if ($null -ne $BadgeCount) {
        $iBadge = $BadgeCount
    } else {
        $iCode  = @($Blocks | Where-Object { $_.Type -eq 'code' }).Count
        $iTable = @($Blocks | Where-Object { $_.Type -eq 'table' }).Count
        $iBadge = $iCode + $iTable
    }

    $sTabAttr = if ($Tab)     { " data-tab='$Tab'" }         else { '' }
    $sCtxAttr = if ($Context) { " data-context='$Context'" } else { '' }
    $sCatAttr = " data-category='" + (& $fnEnc $Title) + "'"

    $sTempFile = [System.IO.Path]::GetTempFileName()
    $oWriter   = [System.IO.StreamWriter]::new($sTempFile, $false, [System.Text.Encoding]::UTF8)

    try {
        $oWriter.WriteLine("<div class='section section-v2 section-detail' id='$Id'$sTabAttr$sCtxAttr$sCatAttr>")
        $oWriter.WriteLine("<h3 class='section-title'>" + (& $fnEnc $Title) + " <span class='badge'>$iBadge</span> <span class='toggle'>&#9660;</span></h3>")
        # padding-bottom on section-content so the last child block
        # (table or <details>) has air under it, mirroring the
        # breathing room V2 sections get from their table container.
        $oWriter.WriteLine("<div class='section-content' style='padding-bottom:12px'>")

        foreach ($hB in $Blocks) {
            switch ($hB.Type) {
                'header' {
                    if (-not $hB.Items -or @($hB.Items).Count -eq 0) { break }
                    $oWriter.WriteLine("<div style='padding:12px 16px;font-size:12px;color:#444;background:#fafafa;border-bottom:1px solid #eee;line-height:1.7'>")
                    foreach ($hI in $hB.Items) {
                        $sL = & $fnEnc $hI.Label
                        $sV = & $fnEnc $hI.Value
                        $oWriter.WriteLine("<div><strong>$sL`:</strong> $sV</div>")
                    }
                    $oWriter.WriteLine("</div>")
                }
                'table' {
                    if (-not $hB.Headers -or -not $hB.Rows -or @($hB.Rows).Count -eq 0) { break }
                    if ($hB.Title) {
                        $oWriter.WriteLine("<h4 style='padding:10px 16px 4px;margin:0;font-size:13px;color:#444'>" + (& $fnEnc $hB.Title) + "</h4>")
                    }
                    # Outer wrapper carries the horizontal margin and
                    # forces scroll when content is wider than the
                    # container (long UUID-style SettingRef values
                    # overflow at the cell level; the wrapper keeps
                    # them inside the section). The table itself is
                    # display:block so width:auto kicks in even with
                    # the global "table { width: max-content }" rule.
                    $oWriter.WriteLine("<div style='margin:0 16px 8px;overflow-x:auto'>")
                    $oWriter.WriteLine("<table style='width:100%;font-size:12px;border-collapse:collapse'>")
                    $oWriter.WriteLine("<thead style='background:#eee'><tr>")
                    foreach ($sH in $hB.Headers) {
                        $oWriter.Write("<th style='padding:4px 8px;text-align:left;border:1px solid #ddd'>" + (& $fnEnc $sH) + "</th>")
                    }
                    $oWriter.WriteLine("</tr></thead><tbody>")
                    foreach ($aRow in $hB.Rows) {
                        $oWriter.Write("<tr>")
                        foreach ($v in $aRow) {
                            $oWriter.Write("<td style='padding:4px 8px;border:1px solid #ddd;vertical-align:top'>" + (& $fnEnc $v) + "</td>")
                        }
                        $oWriter.WriteLine("</tr>")
                    }
                    $oWriter.WriteLine("</tbody></table>")
                    $oWriter.WriteLine("</div>")
                }
                'code' {
                    if ([string]::IsNullOrEmpty($hB.Body)) { break }
                    $sAccent = if ($hB.Accent) { $hB.Accent } else { 'primary' }
                    $oA = if ($hAccent.ContainsKey($sAccent)) { $hAccent[$sAccent] } else { $hAccent['primary'] }
                    $bOpen = [bool]$hB.Open
                    $sOpen = if ($bOpen) { ' open' } else { '' }
                    $sLabel = & $fnEnc $hB.Title
                    $sLang  = if ($hB.Language) { ' <span style=''color:#888;font-weight:normal''>(' + (& $fnEnc $hB.Language) + ', ' + $hB.Body.Length + ' chars)</span>' } else { ' <span style=''color:#888;font-weight:normal''>(' + $hB.Body.Length + ' chars)</span>' }
                    $sBody  = & $fnEnc $hB.Body
                    # Slug for the language class consumed by the
                    # report's client-side highlighter. Lowercased
                    # and stripped to [a-z0-9-] so callers can pass
                    # "PowerShell" / "powershell" / "PowerShell 7"
                    # interchangeably.
                    $sLangSlug = if ($hB.Language) {
                        ([string]$hB.Language).ToLowerInvariant() -replace '[^a-z0-9]+', '-' -replace '(^-|-$)', ''
                    } else { '' }
                    $sCodeClass = if ($sLangSlug) { " class='language-$sLangSlug'" } else { '' }
                    $oWriter.WriteLine("<details style='margin:6px 16px'$sOpen>")
                    $oWriter.WriteLine("<summary style='cursor:pointer;color:$($oA.Color);font-size:12px;font-weight:600'>$sLabel$sLang</summary>")
                    $oWriter.WriteLine("<pre style='background:#fff;border:1px solid $($oA.Border);border-radius:3px;padding:8px;margin-top:6px;font-family:Consolas,monospace;font-size:11px;line-height:1.4;overflow-x:auto;max-height:400px;overflow-y:auto'><code$sCodeClass>$sBody</code></pre>")
                    $oWriter.WriteLine("</details>")
                }
                'text' {
                    if ([string]::IsNullOrEmpty($hB.Body)) { break }
                    if ($hB.Title) {
                        $oWriter.WriteLine("<h4 style='padding:10px 16px 4px;margin:0;font-size:13px;color:#444'>" + (& $fnEnc $hB.Title) + "</h4>")
                    }
                    $oWriter.WriteLine("<div style='padding:4px 16px 12px;font-size:12px;color:#444;line-height:1.5'>" + (& $fnEnc $hB.Body) + "</div>")
                }
                'kv' {
                    if (-not $hB.Items -or @($hB.Items).Count -eq 0) { break }
                    if ($hB.Title) {
                        $oWriter.WriteLine("<h4 style='padding:10px 16px 4px;margin:0;font-size:13px;color:#444'>" + (& $fnEnc $hB.Title) + "</h4>")
                    }
                    # No tinted background (unlike 'header'): kv
                    # blocks repeat mid-section and the tint would
                    # become noise.
                    $oWriter.WriteLine("<div style='padding:4px 16px 8px;font-size:12px;color:#444;line-height:1.7'>")
                    foreach ($hI in $hB.Items) {
                        $sL = & $fnEnc $hI.Label
                        $sV = & $fnEnc $hI.Value
                        $oWriter.WriteLine("<div><strong>$sL`:</strong> $sV</div>")
                    }
                    $oWriter.WriteLine("</div>")
                }
                default {
                    Write-Warning "ConvertTo-HTMLDetailSection : unknown block type '$($hB.Type)' - skipped"
                }
            }
        }

        $oWriter.WriteLine("</div>") # section-content
        $oWriter.WriteLine("</div>") # section
    } finally {
        $oWriter.Close()
    }
    return $sTempFile
}
