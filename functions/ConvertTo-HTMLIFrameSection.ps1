function ConvertTo-HTMLIFrameSection {
    <#
    .SYNOPSIS
        Builds a report section whose content is an embedded iframe.

    .DESCRIPTION
        Produces the same section wrapper as ConvertTo-HTMLSectionV2 (a collapsible
        .section block carrying data-tab / data-category so it slots into a tab and the
        sidebar) but, instead of a data table, its content is an <iframe> pointing at
        another HTML file. Use it to embed a standalone HTML document (a gpresult RSoP
        report, a rendered log, ...) as one section inline among the regular tables of a
        tab - as opposed to the tab-level ExternalSections mechanism, which hides the
        inline sections of its tab.

        The referenced file is loaded by the browser via the iframe src (a relative path
        resolved against the main report's location), so it works offline from file://.

    .PARAMETER Title
        The display title of the section (also its sidebar category).

    .PARAMETER Id
        Unique HTML id for the section.

    .PARAMETER Src
        The iframe src, relative to the main report HTML file
        (e.g. "MyReport_items/gpresult_srv01.html").

    .PARAMETER Tab
        The tab name this section belongs to.

    .PARAMETER Context
        The context/filter group.

    .PARAMETER Height
        Iframe height in pixels. Default: 850.

    .PARAMETER Legend
        Optional legend text displayed below the iframe.

    .OUTPUTS
        [string] Path to a temp file containing the HTML section.

    .NOTES
        Author  : Loic Ade
        Version : 1.0.0

        Version History:
        1.0.0 - Initial version
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)]
        [string]$Title,

        [Parameter(Mandatory)]
        [string]$Id,

        [Parameter(Mandatory)]
        [string]$Src,

        [string]$Tab,

        [string]$Context,

        [int]$Height = 850,

        [string]$Legend
    )

    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

    function Protect-Attr { Param([string]$Value) ([System.Web.HttpUtility]::HtmlAttributeEncode($Value)) -replace "'", '&#39;' }

    $sTabAttr = if ($Tab)     { " data-tab='$(Protect-Attr $Tab)'" } else { "" }
    $sCtxAttr = if ($Context) { " data-context='$(Protect-Attr $Context)'" } else { "" }
    $sCatAttr = " data-category='$(Protect-Attr $Title)'"
    $sSrcEnc  = Protect-Attr $Src
    $sTitleEnc = [System.Web.HttpUtility]::HtmlEncode($Title)

    $sTempFile = [System.IO.Path]::GetTempFileName()
    $oWriter = [System.IO.StreamWriter]::new($sTempFile, $false, [System.Text.Encoding]::UTF8)
    try {
        $oWriter.WriteLine("<div class='section section-v2' id='$Id'$sTabAttr$sCtxAttr$sCatAttr>")
        $oWriter.WriteLine("<h3 class='section-title'>$sTitleEnc <span class='toggle'>&#9660;</span></h3>")
        $oWriter.WriteLine("<div class='section-content'>")
        $oWriter.WriteLine("<iframe src='$sSrcEnc' loading='lazy' style='width:100%;height:${Height}px;border:1px solid #ddd;background:#fff;display:block'></iframe>")
        if ($Legend) {
            $oWriter.WriteLine("<p style='padding:8px 16px;color:#888;font-style:italic;font-size:13px'>$([System.Web.HttpUtility]::HtmlEncode($Legend))</p>")
        }
        $oWriter.WriteLine("</div>")
        $oWriter.WriteLine("</div>")
    } finally {
        $oWriter.Close()
    }
    return $sTempFile
}
