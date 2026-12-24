function New-HTMLReport {
    <#
    .SYNOPSIS
        Generates a complete standalone HTML report file with navigation, sidebar, and interactive tables.

    .DESCRIPTION
        Assembles an HTML document from pre-built section content (from ConvertTo-HTMLSection),
        wrapping it in a full UI shell with top navigation bar, sidebar with context selector
        and category list, and all interactive JavaScript (column management, CSV export,
        column filters, JSON viewer, clickable object links, column resize/reorder).

    .PARAMETER Title
        The report title displayed in the browser tab and top bar.

    .PARAMETER Brand
        Short brand text for the top-left corner. Default: "Export".

    .PARAMETER DeviceInfo
        Device description text for the top-right corner (e.g. "FW01 - v11.1").

    .PARAMETER SectionsHTML
        Pre-built HTML string containing all sections (output of ConvertTo-HTMLSection calls).

    .PARAMETER Tabs
        Array of tab names. The first tab is active by default.
        Example: @("policies", "objects", "gateways")

    .PARAMETER Contexts
        Hashtable mapping tab names to context arrays. Each context is a hashtable with
        name, depth (for indentation), and optionally parent (for inheritance).
        Example: @{ "policies" = @(@{name="Pkg1";depth=0}, @{name="Pkg2";depth=0}) }

    .PARAMETER ContextLabels
        Hashtable mapping tab names to the dropdown label text.
        Example: @{ "policies" = "Policy Package"; "network" = "Template" }

    .PARAMETER AccentColor
        CSS color for active tab, badges, etc. Default: "#f06a35".

    .PARAMETER NavColor
        CSS background color for the top bar. Default: "#0a2540".

    .PARAMETER FilePath
        Full path for the output HTML file.

    .PARAMETER ObjectCount
        Total number of objects exported (shown in top-right info).

    .OUTPUTS
        [System.IO.FileInfo] The generated HTML file.
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)]
        [string]$Title,

        [string]$Brand = "Export",

        [string]$DeviceInfo = "",

        [string]$SectionsHTML = "",

        [string[]]$SectionFiles = @(),

        [Parameter(Mandatory)]
        [string[]]$Tabs,

        [hashtable]$Contexts = @{},

        [hashtable]$ContextLabels = @{},

        [string]$AccentColor = "#f06a35",

        [string]$NavColor = "#0a2540",

        [Parameter(Mandatory)]
        [string]$FilePath,

        [int]$ObjectCount = 0,

        [int]$SidebarWidth = 260,

        [hashtable]$ExternalSections = @{},

        # Optional total generation duration. When provided, the export
        # date in the top bar gets a tooltip ("Generated in HH:mm:ss")
        # so an auditor can compare run durations across versions
        # without re-running the export. Caller is responsible for
        # measuring (typically a Stopwatch started at the top of the
        # exporter's Process block).
        [AllowNull()]
        [Nullable[timespan]]$GenerationDuration
    )

    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

    $sExportDate = Get-Date -Format "yyyy-MM-dd HH:mm:ss"

    # Tooltip carrying the generation duration on hover of the export
    # date in the top bar. Persists in the HTML so cross-run timing
    # comparisons survive without keeping the console output around.
    $sDateTitle = if ($null -ne $GenerationDuration) {
        " title=`"Generated in $($GenerationDuration.ToString('hh\:mm\:ss'))`""
    } else { "" }

    # Build tab buttons
    $sTabButtons = ""
    $bFirst = $true
    foreach ($sTab in $Tabs) {
        $sActive = if ($bFirst) { " active" } else { "" }
        # Display the tab id verbatim. HTML-encode for safety so a
        # tab name carrying ', &, < or > does not break the attribute
        # or the inner text - matters when the id is sourced from a
        # config-supplied name out of caller's direct control.
        $sTabEnc = [System.Net.WebUtility]::HtmlEncode($sTab)
        $sTabButtons += "<button class='tab$sActive' data-tab='$sTabEnc'>$sTabEnc</button>`n"
        $bFirst = $false
    }

    # Build JS tabs array
    $sTabsJs = "[" + (($Tabs | ForEach-Object { "'$_'" }) -join ",") + "]"

    # Build JS contexts per tab
    $aContextLines = @()
    foreach ($sTab in $Tabs) {
        if ($Contexts.ContainsKey($sTab) -and $Contexts[$sTab].Count -gt 0) {
            $aItems = $Contexts[$sTab] | ForEach-Object {
                $sParent  = if ($_.parent)         { ",`"parent`":`"$($_.parent)`"" } else { "" }
                # notFilterable items are kept in the dropdown so the
                # auditor sees the full hierarchy (parent domains of
                # scoped children, e.g. eu.contoso.com when only its
                # children are in scope), but rendered as disabled
                # options - clicks pass through and the actual scope
                # set remains the leaves alone.
                $sNotFilt = if ($_.notFilterable)  { ',"notFilterable":true' } else { "" }
                "{`"name`":`"$($_.name)`",`"depth`":$($_.depth)$sParent$sNotFilt}"
            }
            $aContextLines += "        '$sTab': [" + ($aItems -join ",") + "]"
        }
    }
    $sContextsJs = if ($aContextLines.Count -gt 0) {
        "{`n" + ($aContextLines -join ",`n") + "`n    }"
    } else { "{}" }

    # Build JS context labels
    $aLabelLines = @()
    foreach ($sKey in $ContextLabels.Keys) {
        $aLabelLines += "'$sKey':'$($ContextLabels[$sKey])'"
    }
    $sContextLabelsJs = "{" + ($aLabelLines -join ",") + "}"

    # Build external sections JS data
    # Format: { "tabName": [ { title: "...", file: "...", count: N }, ... ] }
    $aExtLines = @()
    foreach ($sTab in $ExternalSections.Keys) {
        $aItems = @($ExternalSections[$sTab] | ForEach-Object {
            $sT = $_.Title -replace "'", "\'"
            $sF = $_.FileName -replace "'", "\'"
            "{title:'$sT',file:'$sF',count:$($_.ObjectCount)}"
        })
        $aExtLines += "'$sTab':[" + ($aItems -join ",") + "]"
    }
    $sExternalSectionsJs = "{" + ($aExtLines -join ",") + "}"

    # External sections base path (subfolder name relative to the HTML file).
    # Callers write their external files (logs, videos, ...) into "<basename>_items/",
    # using internal subfolders when they have multiple categories
    # (e.g. "<basename>_items/videos/<app>/file.html").
    $sExternalBase = ""
    if ($ExternalSections.Count -gt 0) {
        $sBaseName = [System.IO.Path]::GetFileNameWithoutExtension($FilePath)
        $sExternalBase = "${sBaseName}_items/"
    }

    # PowerShell syntax-highlighter. Light theme (matches the
    # report's white background). Tokenises any <code> tagged
    # class="language-powershell" or "language-ps1" on
    # DOMContentLoaded.
    #
    # Lives here rather than as a separate file so the report
    # stays a single standalone HTML and works fully offline.
    # Single-quoted here-strings (@'...'@) so neither $-variables
    # nor PowerShell sub-expressions are evaluated inside the JS
    # body.
    $sPSHighlighterCSS = @'
    /* PowerShell syntax highlighter (light theme) */
    pre code.language-powershell, pre code.language-ps1 { color: #1f1f1f; }
    pre code .ps-cmt { color: #6a9955; font-style: italic; }
    pre code .ps-kw  { color: #af00db; font-weight: 600; }
    pre code .ps-str { color: #a31515; }
    pre code .ps-var { color: #001080; }
    pre code .ps-cmd { color: #795e26; }
    pre code .ps-typ { color: #267f99; }
    pre code .ps-num { color: #098658; }
    pre code .ps-op  { color: #c2185b; }
'@

    $sPSHighlighterJS = @'
(function(){
    var KW = /^(function|filter|param|begin|process|end|dynamicparam|if|elseif|else|switch|foreach|for|while|do|until|break|continue|return|throw|try|catch|finally|trap|in|new|true|false|null|configuration|class|enum|using|hidden|static|exit|where|select|sort)$/i;
    var OP = /^-(eq|ne|lt|le|gt|ge|and|or|xor|not|match|notmatch|imatch|cmatch|inotmatch|cnotmatch|like|notlike|ilike|clike|inotlike|cnotlike|contains|notcontains|icontains|ccontains|inotcontains|cnotcontains|in|notin|is|isnot|as|replace|ireplace|creplace|split|isplit|csplit|join|band|bor|bnot|bxor|shl|shr|f)$/i;
    // Cmdlets follow Verb-Noun. PowerShell is case-insensitive on
    // cmdlet names so "write-verbose" must colourise like
    // "Write-Verbose". One+ letters, hyphen, one+ letters.
    var CMD = /^[A-Za-z]+-[A-Za-z][\w-]*$/;
    function tokenize(src) {
        var toks = [], n = src.length, i = 0;
        while (i < n) {
            var c = src[i];
            if (c === '<' && src[i+1] === '#') {
                var e = src.indexOf('#>', i+2); e = e < 0 ? n : e + 2;
                toks.push(['cmt', src.slice(i, e)]); i = e; continue;
            }
            if (c === '#') {
                var nl = src.indexOf('\n', i); nl = nl < 0 ? n : nl;
                toks.push(['cmt', src.slice(i, nl)]); i = nl; continue;
            }
            if (c === '@' && (src[i+1] === '"' || src[i+1] === "'")) {
                var q = src[i+1], e2 = src.indexOf(q + '@', i+2); e2 = e2 < 0 ? n : e2 + 2;
                toks.push(['str', src.slice(i, e2)]); i = e2; continue;
            }
            if (c === '"') {
                var j = i + 1;
                while (j < n) {
                    if (src[j] === '`') { j += 2; continue; }
                    if (src[j] === '"') { j++; break; }
                    j++;
                }
                toks.push(['str', src.slice(i, j)]); i = j; continue;
            }
            if (c === "'") {
                var j2 = i + 1;
                while (j2 < n) {
                    if (src[j2] === "'") {
                        if (src[j2+1] === "'") { j2 += 2; continue; }
                        j2++; break;
                    }
                    j2++;
                }
                toks.push(['str', src.slice(i, j2)]); i = j2; continue;
            }
            if (c === '$') {
                var j3 = i + 1;
                if (src[j3] === '{') {
                    var ce = src.indexOf('}', j3); j3 = ce < 0 ? n : ce + 1;
                } else {
                    while (j3 < n && /[\w:]/.test(src[j3])) j3++;
                }
                toks.push(['var', src.slice(i, j3)]); i = j3; continue;
            }
            if (c === '[') {
                var ce2 = src.indexOf(']', i + 1);
                if (ce2 > i + 1) {
                    var inner = src.slice(i+1, ce2);
                    if (/^[A-Za-z_][\w.\[\],+]*$/.test(inner)) {
                        toks.push(['typ', src.slice(i, ce2+1)]); i = ce2 + 1; continue;
                    }
                }
                toks.push(['raw', c]); i++; continue;
            }
            if (c >= '0' && c <= '9') {
                var j4 = i;
                while (j4 < n && /[\d.xXa-fA-F]/.test(src[j4])) j4++;
                while (j4 < n && /[KMGTbBlLuUdD]/.test(src[j4])) j4++;
                toks.push(['num', src.slice(i, j4)]); i = j4; continue;
            }
            if (c === '-' && /[A-Za-z]/.test(src[i+1] || '')) {
                var j5 = i + 1;
                while (j5 < n && /[A-Za-z]/.test(src[j5])) j5++;
                var w0 = src.slice(i, j5);
                // Operators (-eq, -match, ...) and parameter names
                // (-Force, -Name, ...) share the same color: the
                // visual distinction matters less than the
                // PowerShell-vs-subtraction distinction. Subtraction
                // (e.g. "5-3") never hits this branch because src[i+1]
                // must be a letter.
                toks.push(['op', w0]); i = j5; continue;
            }
            if (/[A-Za-z_]/.test(c)) {
                var j6 = i;
                while (j6 < n && /[\w-]/.test(src[j6])) j6++;
                var w = src.slice(i, j6);
                if (KW.test(w)) toks.push(['kw', w]);
                else if (CMD.test(w)) toks.push(['cmd', w]);
                else toks.push(['raw', w]);
                i = j6; continue;
            }
            toks.push(['raw', c]); i++;
        }
        return toks;
    }
    function escapeHtml(s) {
        return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    }
    function highlight(src) {
        var toks = tokenize(src), out = '';
        for (var k = 0; k < toks.length; k++) {
            var t = toks[k], esc = escapeHtml(t[1]);
            if (t[0] === 'raw') out += esc;
            else out += '<span class="ps-' + t[0] + '">' + esc + '</span>';
        }
        return out;
    }
    function applyTo(root) {
        (root || document).querySelectorAll('pre code.language-powershell, pre code.language-ps1').forEach(function(el) {
            if (el.dataset.psHl) return;
            el.innerHTML = highlight(el.textContent);
            el.dataset.psHl = '1';
        });
    }
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', function() { applyTo(); });
    } else {
        applyTo();
    }
    // Expose so future <details>-injected blocks can call it too.
    window._highlightPowerShell = applyTo;
})();
'@

    $sHTML = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="external-base" content="$sExternalBase">
<title>$([System.Web.HttpUtility]::HtmlEncode($Title))</title>
<style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; background: #f0f2f5; color: #333; min-height: 100vh; }

    .topbar { position: fixed; top: 0; left: 0; right: 0; height: 48px; background: $NavColor; color: #fff; display: flex; align-items: center; justify-content: space-between; padding: 0 20px; z-index: 100; box-shadow: 0 2px 8px rgba(0,0,0,0.3); }
    .topbar-left { display: flex; align-items: center; gap: 6px; flex: 1 1 auto; min-width: 0; }
    .tab-strip { display: flex; align-items: center; gap: 6px; flex: 0 1 auto; min-width: 0; overflow: hidden; }
    .tab-strip .tab { flex: 0 0 auto; white-space: nowrap; }
    .tab-strip .tab.tab-hidden { display: none; }
    .tab-overflow { flex: 0 0 auto; background: rgba(255,255,255,0.1); border: none; color: #fff; font-size: 13px; font-weight: 600; padding: 6px 10px; cursor: pointer; border-radius: 4px; white-space: nowrap; }
    .tab-overflow:hover { background: rgba(255,255,255,0.2); }
    .tab-overflow[hidden] { display: none; }
    .tab-menu { position: fixed; top: 52px; z-index: 101; min-width: 220px; max-width: 360px; max-height: 70vh; display: flex; flex-direction: column; background: #fff; color: #333; border-radius: 6px; box-shadow: 0 6px 24px rgba(0,0,0,0.3); overflow: hidden; }
    .tab-menu[hidden] { display: none; }
    .tab-menu input { border: none; border-bottom: 1px solid #ddd; padding: 8px 10px; font-size: 13px; outline: none; }
    .tab-menu-list { overflow-y: auto; }
    .tab-menu-item { display: block; width: 100%; text-align: left; background: none; border: none; padding: 7px 12px; font-size: 13px; cursor: pointer; color: #333; }
    .tab-menu-item:hover { background: #eef2f7; }
    .topbar-right { flex: 0 0 auto; margin-left: 12px; }
    .topbar-right { font-size: 12px; color: #a0b4c8; white-space: nowrap; }
    .brand { font-weight: 700; font-size: 15px; color: #fff; margin-right: 16px; }
    .tab { background: none; border: none; color: #a0b4c8; font-size: 13px; font-weight: 500; padding: 6px 14px; cursor: pointer; border-radius: 4px; }
    .tab:hover { color: #fff; background: rgba(255,255,255,0.1); }
    .tab.active { color: #fff; background: $AccentColor; }

    .sidebar { position: fixed; top: 48px; left: 0; bottom: 0; width: var(--sidebar-width, 260px); background: #0e2a3f; color: #c0d0e0; overflow-y: auto; z-index: 98; border-right: 1px solid #1e4568; }
    .sidebar-resize { position: fixed; top: 48px; bottom: 0; width: 5px; cursor: col-resize; z-index: 99; left: var(--sidebar-width, 260px); }
    .sidebar-resize:hover, .sidebar-resize.active { background: $AccentColor; }
    .context-selector { padding: 12px 16px; border-bottom: 1px solid #1e4568; }
    .context-selector label { display: block; font-size: 11px; text-transform: uppercase; letter-spacing: 0.5px; color: #6a8ba8; margin-bottom: 6px; }
    .context-select { width: 100%; background: #15344e; color: #e0e8f0; border: 1px solid #2a5a7e; border-radius: 4px; padding: 7px 10px; font-size: 13px; cursor: pointer; }
    .context-selector.hidden { display: none; }
    .category-list { list-style: none; padding: 8px 0; }
    .category-item { display: flex; align-items: center; padding: 7px 16px; font-size: 13px; cursor: pointer; border-left: 3px solid transparent; }
    .category-item:hover { background: rgba(255,255,255,0.05); color: #fff; }
    .category-item.active { background: rgba(255,255,255,0.1); color: #fff; border-left-color: $AccentColor; }
    .category-item.active .cat-badge { background: $AccentColor; color: #fff; }
    .category-item .cat-badge { margin-left: auto; background: #1e4568; color: #8ab4d4; font-size: 11px; padding: 1px 7px; border-radius: 8px; }

    .main { margin-left: var(--sidebar-width, 260px); margin-top: 48px; padding: 24px 30px 40px; }

    /* Sticky stack during page scroll: section title -> row-filters -> thead.
       Each layer sits below the previous one. The actual `top` offsets are
       computed at runtime (see recomputeStickyOffsets) because title and
       filter rows can wrap; the values below are fall-back defaults so the
       layout looks OK before JS has run. Section has no overflow so the
       sticky children can float above sibling sections during page scroll;
       table-container carries the horizontal scroll instead. */
    .section { background: #fff; border-radius: 6px; margin-bottom: 12px; box-shadow: 0 1px 3px rgba(0,0,0,0.08); }
    .section-title { padding: 11px 16px; background: #f8f9fa; cursor: pointer; user-select: none; font-size: 14px; border-bottom: 1px solid #e9ecef; display: flex; align-items: center; position: sticky; top: 48px; z-index: 12; border-top-left-radius: 6px; border-top-right-radius: 6px; }
    .section-title:hover { background: #e9ecef; }
    .section-title .badge { background: $AccentColor; color: #fff; font-size: 11px; padding: 2px 8px; border-radius: 10px; margin-left: 10px; font-weight: 400; }
    .section-title .toggle { margin-left: 12px; font-size: 12px; }
    .section-title.collapsed .toggle { transform: rotate(-90deg); }
    .section-content { border-bottom-left-radius: 6px; border-bottom-right-radius: 6px; }
    /* table-container always carries internal horizontal scroll for wide
       tables. The native thead inside is sticky to top:0 of the container
       (mostly a no-op since the container has no vertical scroll). The real
       page-scroll sticky behaviour for column headers is provided by a JS-
       managed floating clone (see updateFloatingTheads) that sits OUTSIDE
       this container so it isn't constrained by its overflow context. */
    .table-container { overflow-x: auto; border-bottom-left-radius: 6px; border-bottom-right-radius: 6px; }
    .section-content thead th { position: sticky; top: 0; z-index: 5; }
    /* Floating thead clone - mirrors the native thead at the page-scroll
       sticky top during page scroll. The overlay itself ignores mouse so
       clicks pass through to the data rows; the filter buttons re-enable
       interaction so they can dispatch the equivalent click on the native
       thead via the document-level handler. */
    .floating-thead { position: fixed; overflow: hidden; z-index: 6; display: none; pointer-events: none; }
    /* Override the global `table { min-width: 100% }` on the clone: with
       that floor in place the cloned table was forced to 100% of the
       overlay width and the browser re-distributed the extra space across
       columns, breaking the alignment with the native table below. */
    .floating-thead table { border-collapse: collapse; table-layout: fixed; min-width: 0; width: auto; }
    /* Inherits the default opacity:0 + th:hover opacity:1 from the native
       rules above; we only need to re-enable pointer-events so the click
       can be forwarded to the native section. */
    .floating-thead .col-filter-btn { pointer-events: auto; }
    /* Resize handles on the clone are clickable too; the mousedown handler
       resolves them back to the native th and syncs widths during drag. */
    .floating-thead .col-resize { pointer-events: auto; }
    /* Whole th catches pointer events so column drag-and-drop works from
       the overlay; the drop handler maps it back to the native column. */
    .floating-thead th { pointer-events: auto; }
    .section.hidden { display: none; }

    .table-toolbar { display: flex; gap: 6px; align-items: center; margin-left: auto; flex-shrink: 0; }
    .table-toolbar button { background: none; border: 1px solid #ccc; color: #555; font-size: 11px; padding: 3px 8px; border-radius: 3px; cursor: pointer; }
    .table-toolbar button:hover { background: #e9ecef; }

    table { width: max-content; min-width: 100%; border-collapse: collapse; font-size: 13px; }
    thead { position: sticky; top: 0; z-index: 1; }
    th { background: $NavColor; color: #fff; text-align: left; padding: 8px 12px; white-space: nowrap; font-weight: 500; position: relative; user-select: none; }
    td { padding: 6px 12px; border-bottom: 1px solid #eee; max-width: 400px; overflow-wrap: break-word; }
    tr:nth-child(even) { background: #f8f9fa; }
    tr:hover { background: #e3f2fd; }

    /* Handle sits entirely INSIDE the th right edge (no overhang). The
       previous right:-3px overflowed into the next sticky th, whose own
       stacking context (added when we made the thead sticky) was painted
       on top and swallowed the click - making columns un-resizable. */
    .col-resize { position: absolute; right: 0; top: 0; bottom: 0; width: 6px; cursor: col-resize; background: transparent; z-index: 2; }
    .col-resize:hover, .col-resize.active { background: $AccentColor; }
    th.dragging { opacity: 0.5; }
    th.drop-target { box-shadow: inset 3px 0 0 $AccentColor; }

    .col-menu { position: fixed; background: #fff; border: 1px solid #ddd; border-radius: 4px; box-shadow: 0 4px 12px rgba(0,0,0,0.15); z-index: 300; padding: 6px 0; min-width: 180px; max-height: 300px; overflow-y: auto; display: none; }
    .col-menu.open { display: block; }
    .col-menu label { display: flex; align-items: center; gap: 6px; padding: 4px 12px; font-size: 12px; cursor: pointer; white-space: nowrap; }
    .col-menu label:hover { background: #f0f2f5; }

    .col-filter-btn { position: absolute; right: 10px; top: 50%; transform: translateY(-50%); background: none; border: none; color: #8ab4d4; font-size: 11px; cursor: pointer; padding: 2px; opacity: 0; }
    th:hover .col-filter-btn { opacity: 1; }
    /* Active-filter cue: the column header stays highlighted and the filter
       icon switches to the accent color and is permanently visible so the
       auditor can tell at a glance which columns are restricting the view. */
    th.col-filtered { background-color: #3a536b; box-shadow: inset 0 -2px 0 $AccentColor; }
    th.col-filtered .col-filter-btn { opacity: 1; color: $AccentColor; }
    .col-filter-menu { position: fixed; background: #fff; border: 1px solid #ddd; border-radius: 4px; box-shadow: 0 4px 12px rgba(0,0,0,0.15); z-index: 310; padding: 8px; min-width: 200px; max-height: 350px; display: none; }
    .col-filter-menu.open { display: flex; flex-direction: column; }
    .col-filter-search-wrap { position: relative; margin-bottom: 6px; }
    .col-filter-search { width: 100%; padding: 5px 22px 5px 8px; border: 1px solid #ddd; border-radius: 3px; font-size: 12px; box-sizing: border-box; }
    .col-filter-search-clear { position: absolute; right: 4px; top: 50%; transform: translateY(-50%); background: none; border: none; cursor: pointer; color: #8a96a4; font-size: 16px; line-height: 1; padding: 0 4px; display: none; }
    .col-filter-search-clear:hover { color: #404a55; }
    .col-filter-search-wrap.has-text .col-filter-search-clear { display: block; }
    /* Range filter for number / date columns: two side-by-side inputs (both
       optional) replacing the free-text search. Same flex pattern as the
       All / None buttons below so they get the exact same horizontal slice
       of the menu - no clear button here on purpose, native date / number
       inputs already expose their own clearing affordances. */
    .col-filter-range-wrap { display: flex; gap: 4px; margin-bottom: 6px; }
    .col-filter-range-wrap input { flex: 1; min-width: 0; padding: 5px 6px; border: 1px solid #ddd; border-radius: 3px; font-size: 12px; box-sizing: border-box; }
    .col-filter-values { overflow-y: auto; max-height: 250px; }
    .col-filter-values label { display: flex; align-items: center; gap: 6px; padding: 2px 4px; font-size: 12px; cursor: pointer; }
    .col-filter-actions { display: flex; gap: 4px; margin-bottom: 6px; }
    .col-filter-actions button { flex: 1; padding: 3px; border: 1px solid #ddd; background: #f8f9fa; border-radius: 3px; font-size: 11px; cursor: pointer; }
    .col-filter-sort { display: flex; gap: 4px; margin-bottom: 6px; align-items: stretch; }
    .col-filter-sort button { flex: 1; padding: 4px 8px; border: 1px solid #ddd; background: #f8f9fa; border-radius: 3px; font-size: 12px; cursor: pointer; display: inline-flex; align-items: center; justify-content: center; gap: 5px; line-height: 1; }
    .col-filter-sort button:hover { background: #e9ecef; border-color: #c8ccd0; }
    .col-filter-sort button .cfs-arrow { font-size: 10px; line-height: 1; color: #4a6480; }
    .col-filter-sort .cfs-type { flex: 0 0 auto; align-self: center; font-size: 9px; color: #8a96a4; padding: 2px 6px; text-transform: uppercase; letter-spacing: 0.5px; background: #eef1f4; border-radius: 10px; }

    tr.disabled-rule { opacity: 0.45; }
    tr.disabled-rule td { text-decoration: line-through; color: #999; }
    tr.row-filter-hidden { display: none !important; }
    .section-row-filters { display: flex; flex-wrap: wrap; gap: 14px; padding: 8px 16px; background: #f5f7fa; border-bottom: 1px solid #e1e4e8; font-size: 12px; color: #555; position: sticky; top: 92px; z-index: 11; }
    .section-row-filters .row-filter { display: inline-flex; align-items: center; gap: 6px; cursor: pointer; user-select: none; }
    .section-row-filters .row-filter input { cursor: pointer; }
    tr.inherited-row { background: #fff8f0 !important; }
    tr.inherited-row td { color: #996633; font-style: italic; }
    tr.inherited-row td:first-child { border-left: 3px solid #f0a060; }

    .obj-link { color: #0969da; text-decoration: none; cursor: pointer; }
    .obj-link:hover { text-decoration: underline; color: $AccentColor; }
    .negate-marker { cursor: help; font-size: 14px; vertical-align: middle; }
    tr.highlight { background: #fff3cd !important; transition: background 5s; }
    .section-title.highlight { background: #fff3cd !important; transition: background 5s; }

    /* V2 emits the full JSON in <code> so the modal handler can pretty-print
       it on click. CSS truncates the visible width; textContent stays intact so
       JSON.parse() in the modal still sees the complete payload. */
    td code {
        background: #f0f0f0; padding: 1px 4px; border-radius: 3px; font-size: 12px; cursor: pointer;
        display: inline-block; max-width: 32em; vertical-align: middle;
        white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
    }
    td code:hover { background: #dde; }
    td code::after { content: ' \1F50D'; opacity: 0.5; font-size: 10px; }

    /* Criteria structured blocks */
    .crit-label { font-size: 10px; text-transform: uppercase; font-weight: 600; color: #6a7a8a; letter-spacing: 0.3px; }
    .crit-sep { height: 1px; background: #e0e4e8; margin: 5px 0; }
    .json-overlay { position: fixed; top: 0; left: 0; right: 0; bottom: 0; background: rgba(0,0,0,0.5); z-index: 500; display: flex; justify-content: center; align-items: center; }
    .json-modal { background: #fff; border-radius: 8px; box-shadow: 0 8px 30px rgba(0,0,0,0.3); max-width: 700px; width: 90%; max-height: 80vh; display: flex; flex-direction: column; }
    .json-modal-header { display: flex; justify-content: space-between; align-items: center; padding: 12px 16px; border-bottom: 1px solid #eee; }
    .json-modal-header span { font-weight: 600; font-size: 14px; }
    .json-modal-close { background: none; border: none; font-size: 20px; cursor: pointer; color: #999; }
    .json-modal-body { padding: 16px; overflow-y: auto; font-family: monospace; font-size: 13px; line-height: 1.5; white-space: pre-wrap; word-break: break-all; }

    @media print {
        .topbar, .sidebar { display: none; }
        .main { margin-left: 0; margin-top: 0; }
        .section.hidden { display: block; }
    }
$sPSHighlighterCSS
</style>
</head>
<body style="--sidebar-width: ${SidebarWidth}px">

<nav class="topbar">
    <div class="topbar-left">
        <span class="brand">$([System.Web.HttpUtility]::HtmlEncode($Brand))</span>
        <div class="tab-strip" id="tabStrip">
        $sTabButtons
        </div>
        <button class="tab-overflow" id="tabOverflowBtn" type="button" hidden title="Show the tabs that do not fit"></button>
    </div>
    <div class="topbar-right">
        <span>$([System.Web.HttpUtility]::HtmlEncode($DeviceInfo)) &middot; <span$sDateTitle>$sExportDate</span> &middot; $ObjectCount objects</span>
    </div>
</nav>
<div class="tab-menu" id="tabMenu" hidden>
    <input type="text" id="tabMenuFilter" placeholder="Filter tabs..." autocomplete="off">
    <div class="tab-menu-list" id="tabMenuList"></div>
</div>

<aside class="sidebar">
    <div class="context-selector" id="contextSelector">
        <label id="contextLabel">Filter</label>
        <select class="context-select" id="contextSelect">
            <option value="__all__">All</option>
        </select>
    </div>
    <ul class="category-list" id="categoryList"></ul>
</aside>
<div class="sidebar-resize" id="sidebarResize"></div>

<main class="main">
__SECTIONS_PLACEHOLDER__
</main>

<div class="col-filter-menu" id="colFilterMenu"></div>

<script>
(function() {
    var tabs = $sTabsJs;
    var allContexts = $sContextsJs;
    var contextLabels = $sContextLabelsJs;
    var externalSections = $sExternalSectionsJs;
    var currentTab = tabs[0];
    var currentFilter = '__all__';
    var mainOriginalHTML = null;
    var currentExternal = null;

    function buildContextDropdown(tabName) {
        var selector = document.getElementById('contextSelector');
        var select = document.getElementById('contextSelect');
        var label = document.getElementById('contextLabel');
        var contexts = allContexts[tabName] || [];

        if (contexts.length === 0) { selector.classList.add('hidden'); return; }
        selector.classList.remove('hidden');
        label.textContent = contextLabels[tabName] || 'Filter';
        select.innerHTML = '<option value="__all__">All</option>';
        contexts.forEach(function(ctx) {
            var opt = document.createElement('option');
            opt.value = ctx.name;
            var indent = '\u00A0\u00A0\u00A0\u00A0'.repeat(ctx.depth || 0);
            opt.textContent = indent + (ctx.depth > 0 ? '\u2514 ' : '') + ctx.name;
            if (ctx.notFilterable) {
                // Parent-of-scope domains: kept for hierarchy
                // continuity but not a valid filter target.
                opt.disabled = true;
                opt.style.color = '#888';
                opt.style.fontStyle = 'italic';
            }
            select.appendChild(opt);
        });
        select.value = '__all__';
    }

    function buildCategoryList() {
        var list = document.getElementById('categoryList');
        list.innerHTML = '';

        // External sections for current tab
        var extItems = externalSections[currentTab];
        if (extItems && extItems.length > 0) {
            extItems.forEach(function(item) {
                var li = document.createElement('li');
                li.className = 'category-item' + (currentExternal === item.file ? ' active' : '');
                li.dataset.extFile = item.file;
                li.innerHTML = item.title + '<span class="cat-badge">' + item.count + '</span>';
                li.addEventListener('click', function() {
                    loadExternalSection(item.file);
                });
                list.appendChild(li);
            });
            return;
        }

        // Inline sections
        var seen = {};
        document.querySelectorAll('.section[data-tab]:not(.hidden)').forEach(function(sec) {
            var cat = sec.dataset.category;
            if (!cat) return;
            // Use category + context as unique key to avoid dedup across contexts
            var ctx = sec.dataset.context || '';
            var uniqueKey = cat + '|' + ctx;
            if (seen[uniqueKey]) return;
            seen[uniqueKey] = true;
            var tbody = sec.querySelector('tbody');
            var count = tbody ? tbody.querySelectorAll('tr').length : 0;
            if (count === 0) { var badge = sec.querySelector('.badge'); if (badge) count = parseInt(badge.textContent) || 0; }
            // Show full display title (with context) in sidebar
            var title = sec.querySelector('.section-title');
            var displayText = title ? title.childNodes[0].textContent.trim() : cat;
            var li = document.createElement('li');
            li.className = 'category-item';
            li.innerHTML = displayText + '<span class="cat-badge">' + count + '</span>';
            li.addEventListener('click', function() {
                document.querySelectorAll('.category-item').forEach(function(c) { c.classList.remove('active'); });
                li.classList.add('active');
                // Compute the target Y off the section container, NOT off
                // its .section-title. The title is position:sticky once
                // we scroll past it, so its getBoundingClientRect().top
                // returns the sticky offset (48) instead of the natural
                // document position. Jumping UP to a section whose title
                // had stuck would otherwise compute a delta of only a
                // dozen pixels and "barely scroll" - the user only sees
                // the title strip and a sliver of content. The .section
                // container is never sticky.
                var yOffset = -60;
                var y = sec.getBoundingClientRect().top + window.pageYOffset + yOffset;
                window.scrollTo({top: y, behavior: 'smooth'});
                // Temporary title highlight - mirrors the row highlight
                // applied by obj-link clicks - so the user gets a visual
                // ack that the click landed on the right section.
                var titleEl = sec.querySelector('.section-title');
                if (titleEl) {
                    titleEl.classList.add('highlight');
                    setTimeout(function() { titleEl.classList.remove('highlight'); }, 5000);
                }
            });
            list.appendChild(li);
        });
    }

    // --- History state management ---
    var skipPushState = false;

    function pushNavState(extra) {
        if (skipPushState) return;
        var state = { tab: currentTab, context: currentFilter, external: null };
        if (extra) { for (var k in extra) state[k] = extra[k]; }
        var hash = '#' + currentTab + (state.external ? '/' + state.external : '');
        history.pushState(state, '', hash);
    }

    window.addEventListener('popstate', function(e) {
        var s = e.state;
        if (!s) return;
        skipPushState = true;
        if (s.external && typeof loadExternalSection === 'function') {
            showTab(s.tab);
            loadExternalSection(s.external);
        } else {
            showTab(s.tab);
            if (s.context && s.context !== '__all__') {
                document.getElementById('contextSelect').value = s.context;
                applyFilter(s.context);
            }
        }
        skipPushState = false;
    });

    // --- External section loading via iframe (fetch blocked on file://) ---
    function loadExternalSection(fileName) {
        var mainEl = document.querySelector('.main');
        if (!mainOriginalHTML) { mainOriginalHTML = mainEl.innerHTML; }
        currentExternal = fileName;

        // Floating-thead overlays live on <body>, not inside .main, so they
        // survive the innerHTML replacement below - but the .section nodes
        // they belong to do not. An overlay left visible (display:block from
        // a prior page-scroll) would be orphaned: updateFloatingTheads only
        // hides overlays whose .section is still in the DOM, so it can never
        // reach one whose section was just destroyed, and the stale header
        // bar persists over the iframe. Remove them all before swapping in
        // the iframe; restoreMainContent rebuilds fresh sections that grow
        // their own overlays again on the next scroll.
        document.querySelectorAll('.floating-thead').forEach(function(o) { o.remove(); });

        var basePath = document.querySelector('meta[name=external-base]');
        var base = basePath ? basePath.content : '';

        // Height = 100vh - topbar (48) - .main padding top+bottom (24+40) so the
        // iframe fits the visible main content area without forcing an outer
        // scrollbar in addition to whatever scroll the iframed page may have.
        mainEl.innerHTML = '<iframe id="extFrame" src="' + base + fileName + '" ' +
            'style="width:100%;border:none;height:calc(100vh - 112px);display:block"></iframe>';

        // Highlight active in sidebar
        document.querySelectorAll('.category-item').forEach(function(c) {
            c.classList.toggle('active', c.dataset.extFile === fileName);
        });
        pushNavState({ external: fileName });
    }

    function restoreMainContent() {
        if (mainOriginalHTML) {
            document.querySelector('.main').innerHTML = mainOriginalHTML;
            currentExternal = null;
        }
    }

    function showTab(tabName) {
        currentTab = tabName; currentFilter = '__all__';
        document.querySelectorAll('.tab').forEach(function(btn) { btn.classList.toggle('active', btn.dataset.tab === tabName); });
        updateTabOverflow();

        // If leaving an external-section tab, restore main content
        if (currentExternal && !externalSections[tabName]) {
            restoreMainContent();
        }

        // If tab has external sections, show them in sidebar and hide inline sections
        if (externalSections[tabName] && externalSections[tabName].length > 0) {
            document.querySelectorAll('.section[data-tab]').forEach(function(sec) { sec.classList.add('hidden'); });
            // Load first external section by default
            if (!currentExternal || !externalSections[tabName].some(function(s) { return s.file === currentExternal; })) {
                loadExternalSection(externalSections[tabName][0].file);
            }
        } else {
            document.querySelectorAll('.section[data-tab]').forEach(function(sec) { sec.classList.toggle('hidden', sec.dataset.tab !== tabName); });
        }

        buildContextDropdown(tabName);
        buildCategoryList();
        pushNavState();
        // Sections that were display:none at first paint have offsetHeight=0,
        // so their thead/filters got the wrong sticky top. Re-measure now
        // that this tab's sections are visible. setTimeout pushes the work
        // past the layout update.
        setTimeout(function() { if (window._refreshSticky) window._refreshSticky(); }, 0);
    }

    function applyFilter(ctx) {
        currentFilter = ctx;
        document.querySelectorAll('.section[data-tab]').forEach(function(sec) {
            if (sec.dataset.tab !== currentTab) { sec.classList.add('hidden'); return; }
            // Sections without a data-context attribute are forest-wide
            // (no specific domain affinity) and stay visible regardless
            // of the sidebar selection. Only sections that explicitly
            // declared a context get filtered against the picked one.
            // The Boolean(...) coercion is required: per WebIDL,
            // passing undefined as the second arg to classList.toggle
            // is treated as 'argument omitted' and falls back to
            // toggle behaviour (the class gets flipped instead of
            // forced off), which would hide forest-wide sections
            // after one filter click and show them after another.
            // Forcing a strict boolean makes the call always FORCE
            // the state.
            var secCtx = sec.dataset.context;
            var shouldHide = Boolean(ctx !== '__all__' && secCtx && secCtx !== ctx);
            sec.classList.toggle('hidden', shouldHide);
        });
        buildCategoryList();
        pushNavState();
        setTimeout(function() { if (window._refreshSticky) window._refreshSticky(); }, 0);
    }

    document.querySelectorAll('.tab').forEach(function(btn) { btn.addEventListener('click', function() { showTab(btn.dataset.tab); }); });

    // Tab overflow: tabs that do not fit in the top bar are hidden and listed in a dropdown
    // (with a filter box), like a browser. The active tab always stays visible.
    function updateTabOverflow() {
        var strip = document.getElementById('tabStrip');
        var ovBtn = document.getElementById('tabOverflowBtn');
        if (!strip || !ovBtn) return;
        var btns = Array.prototype.slice.call(strip.querySelectorAll('.tab'));
        btns.forEach(function(b) { b.classList.remove('tab-hidden'); });
        ovBtn.hidden = true;
        strip.style.flex = '0 1 auto';
        var left = document.querySelector('.topbar-left');
        var brand = left.querySelector('.brand');
        var avail = left.clientWidth - brand.offsetWidth - 16 /* brand margin */ - 12;
        var widths = btns.map(function(b) { return b.offsetWidth; });
        var gap = 6;
        var total = widths.reduce(function(a, w) { return a + w + gap; }, -gap);
        if (total <= avail) { buildTabMenu([]); return; }
        ovBtn.hidden = false;
        ovBtn.textContent = '\u00BB ' + btns.length;
        avail -= ovBtn.offsetWidth + gap;
        var activeIdx = btns.findIndex(function(b) { return b.classList.contains('active'); });
        var shown = [], used = 0, i;
        for (i = 0; i < btns.length; i++) {
            var need = widths[i] + (shown.length ? gap : 0);
            if (used + need > avail) break;
            shown.push(i); used += need;
        }
        if (activeIdx >= 0 && shown.indexOf(activeIdx) < 0) {
            var needA = widths[activeIdx] + gap;
            while (shown.length && used + needA > avail) {
                var last = shown.pop(); used -= widths[last] + (shown.length ? gap : 0);
            }
            shown.push(activeIdx);
        }
        var hiddenIdx = [];
        btns.forEach(function(b, k) {
            if (shown.indexOf(k) < 0) { b.classList.add('tab-hidden'); hiddenIdx.push(k); }
        });
        ovBtn.textContent = '\u00BB ' + hiddenIdx.length;
        buildTabMenu(hiddenIdx.map(function(k) { return btns[k].dataset.tab; }));
    }

    var tabMenuNames = [];
    function buildTabMenu(names) {
        tabMenuNames = names;
        renderTabMenu();
        if (!names.length) closeTabMenu();
    }
    function renderTabMenu() {
        var list = document.getElementById('tabMenuList');
        var q = document.getElementById('tabMenuFilter').value.toLowerCase();
        list.innerHTML = '';
        tabMenuNames.forEach(function(n) {
            if (q && n.toLowerCase().indexOf(q) < 0) return;
            var it = document.createElement('button');
            it.type = 'button'; it.className = 'tab-menu-item'; it.textContent = n;
            it.addEventListener('click', function() { closeTabMenu(); showTab(n); });
            list.appendChild(it);
        });
    }
    function closeTabMenu() { document.getElementById('tabMenu').hidden = true; }
    document.getElementById('tabOverflowBtn').addEventListener('click', function(e) {
        e.stopPropagation();
        var menu = document.getElementById('tabMenu');
        if (!menu.hidden) { closeTabMenu(); return; }
        var r = this.getBoundingClientRect();
        menu.style.left = Math.max(4, Math.min(r.left, window.innerWidth - 370)) + 'px';
        menu.hidden = false;
        var f = document.getElementById('tabMenuFilter'); f.value = ''; renderTabMenu(); f.focus();
    });
    document.getElementById('tabMenuFilter').addEventListener('input', renderTabMenu);
    document.addEventListener('click', function(e) { if (!e.target.closest('#tabMenu')) closeTabMenu(); });
    document.addEventListener('keydown', function(e) { if (e.key === 'Escape') closeTabMenu(); });
    window.addEventListener('resize', updateTabOverflow);
    window.addEventListener('load', updateTabOverflow);
    document.getElementById('contextSelect').addEventListener('change', function() { applyFilter(this.value); });

    // Section toggle
    document.addEventListener('click', function(e) {
        var title = e.target.closest('.section-title');
        if (!title || e.target.closest('.table-toolbar')) return;
        title.classList.toggle('collapsed');
        var content = title.nextElementSibling;
        if (content) content.style.display = title.classList.contains('collapsed') ? 'none' : '';
    });

    // Object link navigation
    function scrollToElement(el, offset) {
        var y = el.getBoundingClientRect().top + window.pageYOffset + (offset || -60);
        window.scrollTo({top: y, behavior: 'smooth'});
    }

    document.addEventListener('click', function(e) {
        var link = e.target.closest('.obj-link');
        if (!link) return;
        e.preventDefault();
        var name = link.dataset.name;

        // Scope the lookup to the section the click originated from: we want
        // links to resolve within the same tab AND same context (domain, device
        // group, etc.) whenever possible, so a GPO named "Default Domain Policy"
        // clicked from context "contoso.com" does not jump to the one in another
        // domain.
        var srcSec = link.closest('.section');
        var srcTab = srcSec ? srcSec.dataset.tab : null;
        var srcCtx = srcSec ? srcSec.dataset.context : null;

        function findSection(name) {
            var all = document.querySelectorAll('.section[data-category="' + CSS.escape(name) + '"]');
            if (!all.length) return null;
            // 1. same tab + same context
            for (var i = 0; i < all.length; i++) {
                if ((!srcTab || all[i].dataset.tab === srcTab) &&
                    (!srcCtx || all[i].dataset.context === srcCtx)) {
                    return all[i];
                }
            }
            // 2. same tab
            for (var j = 0; j < all.length; j++) {
                if (!srcTab || all[j].dataset.tab === srcTab) return all[j];
            }
            // 3. fallback: first match
            return all[0];
        }

        // Priority 1: find a section with this name as category (e.g. group detail section)
        var sec = findSection(name);
        if (sec) {
            if (sec.classList.contains('hidden')) { showTab(sec.dataset.tab); sec.classList.remove('hidden'); }
            var secTitle = sec.querySelector('.section-title');
            if (secTitle && secTitle.classList.contains('collapsed')) { secTitle.classList.remove('collapsed'); secTitle.nextElementSibling.style.display = ''; }
            // Pass the .section container, not its .section-title:
            // the title is position:sticky and would return the
            // sticky offset (48) instead of its natural position
            // for sections we've already scrolled past, breaking
            // jumps that go UP the page. See sidebar item handler
            // for the same fix.
            scrollToElement(sec);
            // Temporary title highlight - same visual ack as the row
            // highlight on row-targeted obj-link clicks.
            if (secTitle) {
                secTitle.classList.add('highlight');
                setTimeout(function() { secTitle.classList.remove('highlight'); }, 5000);
            }
            return;
        }

        // Priority 2: find a row with this name. A data-name can repeat
        // across tabs (per-server audit tabs share PIDs, service names, ...)
        // so a plain document-wide lookup could jump to another tab's row.
        // Prefer same tab + context, then same tab, then anywhere - mirroring
        // findSection's scoping above.
        var rowCandidates = document.querySelectorAll('tr[data-name="' + CSS.escape(name) + '"]');
        var row = null;
        for (var ri = 0; ri < rowCandidates.length && !row; ri++) {
            var rSec = rowCandidates[ri].closest('.section');
            if (rSec && (!srcTab || rSec.dataset.tab === srcTab) && (!srcCtx || rSec.dataset.context === srcCtx)) { row = rowCandidates[ri]; }
        }
        for (var rj = 0; rj < rowCandidates.length && !row; rj++) {
            var rSec2 = rowCandidates[rj].closest('.section');
            if (rSec2 && (!srcTab || rSec2.dataset.tab === srcTab)) { row = rowCandidates[rj]; }
        }
        if (!row && rowCandidates.length) { row = rowCandidates[0]; }
        if (row) {
            var sec2 = row.closest('.section');
            if (sec2 && sec2.classList.contains('hidden')) { showTab(sec2.dataset.tab); sec2.classList.remove('hidden'); }
            var secTitle2 = sec2 ? sec2.querySelector('.section-title') : null;
            if (secTitle2 && secTitle2.classList.contains('collapsed')) { secTitle2.classList.remove('collapsed'); secTitle2.nextElementSibling.style.display = ''; }
            row.scrollIntoView({behavior: 'smooth', block: 'center'});
            row.classList.add('highlight');
            setTimeout(function() { row.classList.remove('highlight'); }, 5000);
        }
    });

    // JSON modal
    var jsonOverlay = null;
    document.addEventListener('click', function(e) {
        if (!e.target.closest('td code')) return;
        try {
            var obj = JSON.parse(e.target.closest('code').textContent);
            if (jsonOverlay) jsonOverlay.remove();
            jsonOverlay = document.createElement('div');
            jsonOverlay.className = 'json-overlay';
            jsonOverlay.innerHTML = '<div class="json-modal"><div class="json-modal-header"><span>JSON</span><button class="json-modal-close">&times;</button></div><div class="json-modal-body">' + JSON.stringify(obj, null, 2) + '</div></div>';
            document.body.appendChild(jsonOverlay);
            jsonOverlay.querySelector('.json-modal-close').addEventListener('click', function() { jsonOverlay.remove(); jsonOverlay = null; });
            jsonOverlay.addEventListener('click', function(ev) { if (ev.target === jsonOverlay) { jsonOverlay.remove(); jsonOverlay = null; } });
        } catch(ex) {}
    });

    // CSV export. Three properties:
    //   1. Visible-only - column filters set tr.style.display='none'
    //      on matching rows and the Columns menu sets th.style.display
    //      ='none' on hidden columns; both must be skipped or the CSV
    //      misrepresents what the user is looking at.
    //   2. Clean header - <th>.textContent embeds the filter-button
    //      triangle (▾) which Excel then ingests as a literal char.
    //      Each th carries dataset.col (the canonical column key) set
    //      by the table builder; prefer it. Fallback: strip the known
    //      indicator codepoints from the text content.
    //   3. UTF-8 BOM - the byte-order mark tells Excel to decode the
    //      file as UTF-8 instead of falling back to Windows-1252
    //      (which renders accented characters and the ▾ glyph as
    //      'â–¾' mojibake). \r\n line terminator is the Windows
    //      convention Excel expects.
    document.addEventListener('click', function(e) {
        var btn = e.target.closest('.btn-csv');
        if (!btn) return;
        e.stopPropagation();
        var table = document.getElementById('table_' + btn.dataset.table);
        if (!table) return;

        var visibleColIdx = [];
        var headerNames = [];
        table.querySelectorAll('thead th').forEach(function(th, i) {
            if (th.style.display === 'none') return;
            visibleColIdx.push(i);
            var name = th.dataset.col || th.textContent.replace(/[▾▼▲▴]/g, '').trim();
            headerNames.push(name);
        });

        var quote = function(s) { return '"' + String(s == null ? '' : s).replace(/"/g, '""') + '"'; };
        var csv = [headerNames.map(quote).join(',')];

        table.querySelectorAll('tbody tr').forEach(function(row) {
            if (row.style.display === 'none') return;
            var cells = row.querySelectorAll('td');
            csv.push(visibleColIdx.map(function(i) {
                return quote(cells[i] ? cells[i].textContent : '');
            }).join(','));
        });

        var blob = new Blob(['﻿' + csv.join('\r\n')], {type: 'text/csv;charset=utf-8'});
        var a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = btn.dataset.table + '.csv';
        a.click();
    });

    // Columns menu
    document.addEventListener('click', function(e) {
        var btn = e.target.closest('.btn-cols');
        if (!btn) return;
        e.stopPropagation();
        var tableId = btn.dataset.table;
        var menu = document.getElementById('colmenu_' + tableId);
        var table = document.getElementById('table_' + tableId);
        if (!menu || !table) return;
        if (menu.classList.contains('open')) { menu.classList.remove('open'); return; }
        document.querySelectorAll('.col-menu.open').forEach(function(m) { m.classList.remove('open'); });
        var ths = Array.from(table.querySelectorAll('thead th'));
        menu.innerHTML = '<label style="font-weight:600;padding:6px 12px;cursor:pointer">Show all</label>';
        menu.querySelector('label').addEventListener('click', function() { menu.querySelectorAll('input').forEach(function(cb) { cb.checked = true; cb.dispatchEvent(new Event('change')); }); });
        ths.forEach(function(th, idx) {
            var label = document.createElement('label');
            var cb = document.createElement('input');
            cb.type = 'checkbox'; cb.checked = th.style.display !== 'none';
            cb.addEventListener('change', function() {
                var d = cb.checked ? '' : 'none';
                th.style.display = d;
                table.querySelectorAll('tbody tr').forEach(function(row) { if (row.children[idx]) row.children[idx].style.display = d; });
                // Drop the cached overlay clone so it's recreated from
                // scratch on the next refresh, picking up the new
                // per-column visibility. Incremental syncing was fragile
                // because cloneNode captured a snapshot at first scroll
                // and stale style.display attributes could survive.
                var sec = table.closest('.section');
                if (sec && sec._floatingThead) {
                    sec._floatingThead.remove();
                    sec._floatingThead = null;
                    sec._floatingTheadTable = null;
                }
                if (window._refreshSticky) window._refreshSticky();
            });
            label.appendChild(cb);
            label.appendChild(document.createTextNode(' ' + (th.dataset.col || th.textContent.trim())));
            menu.appendChild(label);
        });
        var rect = btn.getBoundingClientRect();
        menu.style.top = rect.bottom + 4 + 'px';
        menu.style.left = Math.max(0, rect.right - 200) + 'px';
        menu.classList.add('open');
    });

    // Update the title badge to show "visible/total" when rows are filtered out
    // (by column-value filter or predefined row-filter checkboxes). When all rows
    // are visible, only "total" is shown - no slash.
    function updateSectionBadge(sec) {
        if (!sec) return;
        var tbl = sec.querySelector('table');
        var badge = sec.querySelector('.section-title .badge');
        if (!tbl || !badge) return;
        var rows = tbl.querySelectorAll('tbody tr');
        var total = rows.length;
        var visible = 0;
        rows.forEach(function(r) {
            if (r.style.display === 'none') return;
            if (r.classList.contains('row-filter-hidden')) return;
            visible++;
        });
        badge.textContent = (visible === total) ? ('' + total) : (visible + '/' + total);
    }

    // --- Column-type detection -------------------------------------------
    // Scans every non-empty cell in the column and classifies the column as:
    //   number  : every cell parses as a finite numeric (with optional sign,
    //             decimal, and thousands separators stripped)
    //   date    : every cell parses to a valid Date AND looks like a date
    //             (ISO-ish prefix to avoid accidentally treating an integer
    //             as an epoch). Excludes pure-number columns from date guess.
    //   string  : fallback (mixed types or text content)
    // Result feeds sortColumnByType so the same view sorts correctly whether
    // the column is counts, timestamps, or names.
    function detectColumnType(table, colIdx) {
        var rows = table.querySelectorAll('tbody tr');
        var numCount = 0, dateCount = 0, totalNonEmpty = 0;
        var numRe = /^-?\d+([.,]\d+)?$/;
        var dateRe = /^\d{4}-\d{1,2}-\d{1,2}([ T]\d{1,2}:\d{2}(:\d{2})?(\.\d+)?(Z|[+\-]\d{2}:?\d{2})?)?$/;
        rows.forEach(function(row) {
            var cell = row.children[colIdx];
            if (!cell) return;
            var t = cell.textContent.trim();
            if (!t) return;
            totalNonEmpty++;
            if (numRe.test(t.replace(/[\s,]/g,''))) numCount++;
            else if (dateRe.test(t) && !isNaN(Date.parse(t))) dateCount++;
        });
        if (totalNonEmpty === 0) return 'string';
        if (numCount === totalNonEmpty) return 'number';
        if (dateCount === totalNonEmpty) return 'date';
        return 'string';
    }

    // Stable sort: re-arranges <tbody> children in place by the chosen
    // column. Empty cells always sink to the bottom regardless of direction
    // so an asc/desc toggle doesn't bury content under blanks.
    function sortColumnByType(table, colIdx, dir, type) {
        var tbody = table.querySelector('tbody');
        if (!tbody) return;
        var rows = Array.from(tbody.querySelectorAll('tr'));
        rows.sort(function(a, b) {
            var ta = a.children[colIdx] ? a.children[colIdx].textContent.trim() : '';
            var tb = b.children[colIdx] ? b.children[colIdx].textContent.trim() : '';
            if (ta === '' && tb === '') return 0;
            if (ta === '') return 1;
            if (tb === '') return -1;
            var cmp = 0;
            if (type === 'number') {
                cmp = parseFloat(ta.replace(/[\s,]/g,'')) - parseFloat(tb.replace(/[\s,]/g,''));
            } else if (type === 'date') {
                cmp = Date.parse(ta) - Date.parse(tb);
            } else {
                cmp = ta.localeCompare(tb, undefined, {numeric:true, sensitivity:'base'});
            }
            return dir === 'desc' ? -cmp : cmp;
        });
        rows.forEach(function(r) { tbody.appendChild(r); });
    }

    // Column filter
    document.addEventListener('click', function(e) {
        var btn = e.target.closest('.col-filter-btn');
        if (!btn) return;
        e.stopPropagation();
        // Toggle behaviour: clicking the arrow that owns the currently-open
        // panel re-closes it. The panel tracks its owner via data-owner so
        // we can compare across rebuilds.
        var menu = document.getElementById('colFilterMenu');
        var btnId = btn._cfId || (btn._cfId = 'cf_' + Math.random().toString(36).slice(2));
        if (menu.classList.contains('open') && menu.dataset.owner === btnId) {
            menu.classList.remove('open');
            return;
        }
        menu.dataset.owner = btnId;
        var th, table, sec;
        var overlayHost = btn.closest('.floating-thead');
        if (overlayHost && overlayHost._originSection) {
            // Click on the floating-thead clone. Resolve to the matching
            // native th via the _nativeTh back-reference set during clone.
            // (Position index can't be used here - the clone only contains
            // VISIBLE columns, so its indices don't map to the native row.)
            sec   = overlayHost._originSection;
            table = sec.querySelector('table');
            var cloneTh = btn.closest('th');
            th = cloneTh._nativeTh;
            if (!th) return;
        } else {
            th    = btn.closest('th');
            table = th.closest('table');
            sec   = table.closest('.section');
        }
        var colIdx = Array.from(th.parentNode.children).indexOf(th);
        var menu = document.getElementById('colFilterMenu');
        // Sentinel used to represent empty cells in the filter
        // checkbox list. Distinct from any real value so a column
        // that happens to contain the literal string "(empty)" stays
        // filterable. The display label is "(empty)" rendered as
        // italic; the checkbox value uses the sentinel for lookup.
        var EMPTY_SENTINEL = '__EMPTY__';
        // Collect distinct values from rows that pass every OTHER
        // column's currently-active filter (Excel-style cross-column
        // awareness). The dropdown for column X should mirror the
        // values actually selectable given the other columns'
        // restrictions. Per-column filter state lives on
        // th._filterChecked (set by applyValueFilter below).
        var theadTr = th.parentNode;
        var vals = {};
        var hasEmptyCells = false;
        table.querySelectorAll('tbody tr').forEach(function(row) {
            for (var i = 0; i < theadTr.children.length; i++) {
                var colTh = theadTr.children[i];
                if (colTh === th) continue;
                if (!colTh._filterChecked) continue;
                var oc = row.children[i];
                var ot = oc ? oc.textContent.trim() : '';
                var ok = (ot === '') ? EMPTY_SENTINEL : ot;
                if (!colTh._filterChecked[ok]) return;
            }
            var cell = row.children[colIdx];
            if (!cell) return;
            var t = cell.textContent.trim();
            if (t) { vals[t] = true; }
            else   { hasEmptyCells = true; }
        });
        // Preserve values currently in this column's saved filter
        // even when other filters hide every row carrying them -
        // otherwise reopening the dropdown would silently lose
        // selections the user already made.
        if (th._filterChecked) {
            Object.keys(th._filterChecked).forEach(function(k) {
                if (k === EMPTY_SENTINEL) { hasEmptyCells = true; }
                else { vals[k] = true; }
            });
        }
        var colType = detectColumnType(table, colIdx);
        // Sort values in the type's natural order. Default Array.sort() is
        // lexicographic, which would interleave "1", "10", "2", "20" — fine
        // for plain strings but jarring on numeric or date columns.
        var sorted = Object.keys(vals).sort(function(a, b) {
            if (colType === 'number') {
                return parseFloat(a.replace(/[\s,]/g,'')) - parseFloat(b.replace(/[\s,]/g,''));
            }
            if (colType === 'date') {
                return Date.parse(a) - Date.parse(b);
            }
            return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
        });
        // Prepend the empty sentinel so blank cells are filterable.
        if (hasEmptyCells) { sorted.unshift(EMPTY_SENTINEL); }
        // For number / date columns the free-text search is swapped out for
        // two optional bounds (min, max) - free-text doesn't really make
        // sense on a numeric or temporal column. Both variants share the
        // .has-text marker so the All/None scoping and clear-button wiring
        // stay uniform downstream.
        var searchHtml;
        if (colType === 'number' || colType === 'date') {
            var inputType = (colType === 'number') ? 'number' : 'date';
            var stepAttr  = (colType === 'number') ? ' step="any"' : '';
            searchHtml = '<div class="col-filter-range-wrap">'
                + '<input type="' + inputType + '" class="col-filter-range-min" placeholder="Min"' + stepAttr + '>'
                + '<input type="' + inputType + '" class="col-filter-range-max" placeholder="Max"' + stepAttr + '>'
                + '</div>';
        } else {
            searchHtml = '<div class="col-filter-search-wrap">'
                + '<input type="text" class="col-filter-search" placeholder="Search...">'
                + '<button class="col-filter-search-clear" title="Clear search">&times;</button>'
                + '</div>';
        }
        // Triangles encoded as HTML numeric entities (&#9650; = ▲ / &#9660; = ▼)
        // because the HTML file is sometimes written ANSI; literal UTF-8
        // arrows would render as â–² / â–¼ when re-read as Latin-1.
        menu.innerHTML = '<div class="col-filter-sort">'
            + '<button class="cfs-asc" title="Sort ascending"><span class="cfs-arrow">&#9650;</span>Asc</button>'
            + '<button class="cfs-desc" title="Sort descending"><span class="cfs-arrow">&#9660;</span>Desc</button>'
            + '<span class="cfs-type" title="Detected column type">' + colType + '</span>'
            + '</div>'
            + searchHtml
            + '<div class="col-filter-actions"><button class="cfa-all">All</button><button class="cfa-none">None</button><button class="cfa-reset" title="Clear this column\'s filter" style="display:none">Reset</button></div>'
            + '<div class="col-filter-values"></div>';
        menu.querySelector('.cfs-asc').addEventListener('click', function() {
            sortColumnByType(table, colIdx, 'asc', colType);
            menu.classList.remove('open');
        });
        menu.querySelector('.cfs-desc').addEventListener('click', function() {
            sortColumnByType(table, colIdx, 'desc', colType);
            menu.classList.remove('open');
        });
        var valsDiv = menu.querySelector('.col-filter-values');
        sorted.forEach(function(val) {
            var lbl = document.createElement('label');
            var cb = document.createElement('input');
            cb.type = 'checkbox';
            // Honor previously-saved selection so reopening a
            // filtered column does not silently reset the filter on
            // first checkbox interaction. When no filter is saved,
            // default every value to checked.
            cb.checked = th._filterChecked ? !!th._filterChecked[val] : true;
            cb.value = val; cb.className = 'fcb';
            lbl.appendChild(cb);
            if (val === EMPTY_SENTINEL) {
                // Italic "(empty)" so a real-text "(empty)" cell
                // stays visually distinguishable from the sentinel.
                var em = document.createElement('em');
                em.textContent = ' (empty)';
                em.style.color = '#888';
                lbl.appendChild(em);
            } else {
                lbl.appendChild(document.createTextNode(' ' + val));
            }
            valsDiv.appendChild(lbl);
        });
        // Park the menu off-screen briefly to measure its actual width, then
        // anchor it under the button. The hardcoded 220 fallback used to be
        // accurate for the string-search variant, but the number/date range
        // variant (two inputs + clear button) is wider and would overflow
        // the viewport when opened on right-edge columns.
        var rect = btn.getBoundingClientRect();
        menu.style.top  = '-9999px';
        menu.style.left = '-9999px';
        menu.classList.add('open');
        var menuW = menu.offsetWidth || 220;
        var left = rect.left;
        if (left + menuW > window.innerWidth - 10) {
            left = window.innerWidth - menuW - 10;
        }
        menu.style.top  = rect.bottom + 4 + 'px';
        menu.style.left = Math.max(0, left) + 'px';
        // Re-applies the column-value filter to the table from the current
        // checkbox state. Factored out so the search-scoped All / None
        // handlers can call it after toggling subsets of the checkboxes.
        // Also flags the column header with .col-filtered so the auditor
        // can see at a glance which columns are restricting the view.
        function applyValueFilter() {
            var checked = {};
            valsDiv.querySelectorAll('.fcb:checked').forEach(function(cb) { checked[cb.value] = true; });
            var total = valsDiv.querySelectorAll('.fcb').length;
            var allChecked = Object.keys(checked).length === total;
            th.classList.toggle('col-filtered', !allChecked);
            // Mirror the filtered marker onto the floating clone so the
            // accent-color highlight is visible when the user is scrolled
            // past the native thead.
            if (sec._floatingTheadTable) {
                var cloneTh = sec._floatingTheadTable.querySelectorAll('th')[colIdx];
                if (cloneTh) cloneTh.classList.toggle('col-filtered', !allChecked);
            }
            // Persist this column's selection so cross-column logic
            // (other dropdowns' value lists, the visibility AND
            // computed below, reopen-honoring of selections) can see
            // it. Cleared when every value is checked - the absence
            // of state means "no filter on this column".
            th._filterChecked = allChecked ? null : checked;

            // Visibility is the AND of every column's saved filter.
            // Each row stays visible iff every column with an
            // _filterChecked accepts its cell value. A single column
            // can no longer overwrite the restrictions another column
            // had set - the bug behind "set filter on A, then set
            // filter on B and A's restrictions vanish".
            table.querySelectorAll('tbody tr').forEach(function(row) {
                var visible = true;
                for (var i = 0; i < theadTr.children.length; i++) {
                    var colTh = theadTr.children[i];
                    if (!colTh._filterChecked) continue;
                    var cell = row.children[i];
                    var t = cell ? cell.textContent.trim() : '';
                    var key = (t === '') ? EMPTY_SENTINEL : t;
                    if (!colTh._filterChecked[key]) { visible = false; break; }
                }
                row.style.display = visible ? '' : 'none';
            });
            updateSectionBadge(sec);
        }

        // Search / range filter: narrows which value labels are visible AND
        // drives the "All / None" scope. When at least one bound is active:
        //   - the wrap gains .has-text so the clear (x) button shows
        //   - the action buttons relabel to "All below" / "None below"
        //   - All / None only toggle the labels currently visible
        var btnAll = menu.querySelector('.cfa-all');
        var btnNone = menu.querySelector('.cfa-none');
        var btnReset = menu.querySelector('.cfa-reset');

        // Detects a non-trivial checkbox selection (some checked,
        // some not). Used to relabel the All / None buttons in the
        // same "below" language the search / range modes use - the
        // partial-state user is just as much "operating on a subset"
        // as the search user, so the labels should mirror that.
        // Also drives the Reset button visibility: a stored
        // _filterChecked means "this column has an active filter"
        // and Reset is the explicit one-click way back to All-on.
        function hasPartialCheckedState() {
            var total = valsDiv.querySelectorAll('.fcb').length;
            if (total === 0) return false;
            var checked = valsDiv.querySelectorAll('.fcb:checked').length;
            return checked > 0 && checked < total;
        }
        function refreshResetButton() {
            if (btnReset) btnReset.style.display = th._filterChecked ? '' : 'none';
        }
        refreshResetButton();
        if (btnReset) {
            btnReset.addEventListener('click', function() {
                valsDiv.querySelectorAll('.fcb').forEach(function(cb) { cb.checked = true; });
                applyValueFilter();
                refreshResetButton();
                if (refreshSearchState) refreshSearchState();
            });
        }

        var searchWrap, refreshSearchState;
        if (colType === 'number' || colType === 'date') {
            searchWrap = menu.querySelector('.col-filter-range-wrap');
            var rangeMin = menu.querySelector('.col-filter-range-min');
            var rangeMax = menu.querySelector('.col-filter-range-max');
            // Parse a single bound or a cell value into a comparable number.
            // For dates we use the epoch milliseconds via Date.parse, which
            // gives us a uniform numeric comparison axis.
            function parseValue(v) {
                if (v === '' || v === null || v === undefined) return null;
                if (colType === 'number') {
                    var n = parseFloat(String(v).replace(/[\s,]/g, ''));
                    return isNaN(n) ? null : n;
                }
                var d = Date.parse(v);
                return isNaN(d) ? null : d;
            }
            refreshSearchState = function() {
                var sMin = rangeMin.value.trim();
                var sMax = rangeMax.value.trim();
                var nMin = parseValue(sMin);
                var nMax = parseValue(sMax);
                // Date input returns YYYY-MM-DD, which parses to midnight.
                // Bumping max to the end-of-day keeps the filter inclusive
                // when cells carry a time component (e.g. 2026-05-21 12:31:01
                // should match a max bound of 2026-05-21).
                if (colType === 'date' && nMax !== null) {
                    nMax += 24 * 60 * 60 * 1000 - 1;
                }
                var hasRange = sMin !== '' || sMax !== '';
                searchWrap.classList.toggle('has-text', hasRange);
                valsDiv.querySelectorAll('label').forEach(function(lbl) {
                    var cb = lbl.querySelector('.fcb');
                    if (!cb) return;
                    var v = parseValue(cb.value);
                    var inRange = v !== null
                        && (nMin === null || v >= nMin)
                        && (nMax === null || v <= nMax);
                    lbl.style.display = inRange ? '' : 'none';
                });
                // Range narrows label set -> "in range". Otherwise
                // a partial checkbox state alone is enough to relabel
                // as "below", mirroring the search variant.
                var showBelow = hasRange || hasPartialCheckedState();
                if (hasRange) {
                    btnAll.textContent  = 'All in range';
                    btnNone.textContent = 'None in range';
                } else {
                    btnAll.textContent  = showBelow ? 'All below'  : 'All';
                    btnNone.textContent = showBelow ? 'None below' : 'None';
                }
            };
            rangeMin.addEventListener('input', refreshSearchState);
            rangeMax.addEventListener('input', refreshSearchState);
        } else {
            searchWrap = menu.querySelector('.col-filter-search-wrap');
            var searchInput = menu.querySelector('.col-filter-search');
            refreshSearchState = function() {
                var q = searchInput.value.toLowerCase();
                var hasText = q.length > 0;
                searchWrap.classList.toggle('has-text', hasText);
                valsDiv.querySelectorAll('label').forEach(function(lbl) {
                    lbl.style.display = lbl.textContent.toLowerCase().includes(q) ? '' : 'none';
                });
                // Label is "below" whenever the dropdown's actions
                // would operate on a non-trivial subset of values -
                // both a text search and a partial checkbox state
                // qualify. has-text stays tied to the text search so
                // the click handlers (which uncheck only display-on
                // labels) keep their existing semantics.
                var showBelow = hasText || hasPartialCheckedState();
                btnAll.textContent  = showBelow ? 'All below'  : 'All';
                btnNone.textContent = showBelow ? 'None below' : 'None';
            };
            searchInput.addEventListener('input', refreshSearchState);
            menu.querySelector('.col-filter-search-clear').addEventListener('click', function() {
                searchInput.value = '';
                refreshSearchState();
                searchInput.focus();
            });
        }
        // All / None semantics:
        //   no search active : All checks every box, None unchecks every box
        //                      (the table-wide reset behaviour).
        //   search active    : "All below" focuses the view to the matched
        //                      values - it checks the visible boxes AND
        //                      unchecks the hidden ones, so the row filter
        //                      collapses to only those rows. "None below"
        //                      excludes the matches - it unchecks the visible
        //                      boxes and leaves the hidden ones as-is.
        btnAll.addEventListener('click', function() {
            var isFiltered = searchWrap.classList.contains('has-text');
            valsDiv.querySelectorAll('label').forEach(function(lbl) {
                var cb = lbl.querySelector('.fcb');
                if (!cb) return;
                if (isFiltered) {
                    cb.checked = (lbl.style.display !== 'none');
                } else {
                    cb.checked = true;
                }
            });
            applyValueFilter();
            refreshResetButton();
            if (refreshSearchState) refreshSearchState();
        });
        btnNone.addEventListener('click', function() {
            var isFiltered = searchWrap.classList.contains('has-text');
            valsDiv.querySelectorAll('label').forEach(function(lbl) {
                var cb = lbl.querySelector('.fcb');
                if (!cb) return;
                if (isFiltered) {
                    if (lbl.style.display !== 'none') cb.checked = false;
                } else {
                    cb.checked = false;
                }
            });
            applyValueFilter();
            refreshResetButton();
            if (refreshSearchState) refreshSearchState();
        });
        menu.addEventListener('change', function(ev) {
            if (!ev.target.classList.contains('fcb')) return;
            applyValueFilter();
            refreshResetButton();
            if (refreshSearchState) refreshSearchState();
        });

        // First-paint label sync: when reopening on a previously
        // partial state, refreshSearchState wires up the "below"
        // label so the user sees the consistent UI immediately
        // rather than after the first checkbox interaction.
        if (refreshSearchState) refreshSearchState();
    });

    // Close menus
    document.addEventListener('click', function(e) {
        if (!e.target.closest('.col-menu') && !e.target.closest('.btn-cols')) document.querySelectorAll('.col-menu.open').forEach(function(m) { m.classList.remove('open'); });
        if (!e.target.closest('.col-filter-menu') && !e.target.closest('.col-filter-btn')) document.getElementById('colFilterMenu').classList.remove('open');
    });

    // Column resize
    // On first resize in a table, snapshot each column's current width as an
    // explicit pixel value on the th, then switch the table to fixed layout
    // so the browser stops auto-distributing. We also drop the stylesheet's
    // `min-width: 100%` (set on plain `table` for nice default rendering)
    // by overriding it to 'auto' INLINE: with that floor still in place, the
    // table couldn't shrink below its container width, and shrinking one
    // column would push the freed pixels into neighbouring columns instead
    // of just narrowing the table. We also leave table.style.width unset so
    // the table can grow OR shrink as columns are resized.
    //
    // The handler also accepts mousedowns on a floating-thead clone: it
    // resolves the clone's th to the native one, then syncs the clone's
    // matching cell width on every move so the overlay tracks the drag in
    // real time.
    document.addEventListener('mousedown', function(e) {
        if (!e.target.classList.contains('col-resize')) return;
        e.preventDefault(); e.stopPropagation();
        var th, table, sec, cloneTh;
        var overlayHost = e.target.closest('.floating-thead');
        if (overlayHost && overlayHost._originSection) {
            sec = overlayHost._originSection;
            table = sec.querySelector('table');
            cloneTh = e.target.parentElement;
            th = cloneTh._nativeTh;
            if (!th) return;
        } else {
            th = e.target.parentElement;
            table = th.closest('table');
            sec = table.closest('.section');
            // Find the matching clone th by native back-reference, if any.
            if (sec && sec._floatingTheadTable) {
                cloneTh = Array.from(sec._floatingTheadTable.querySelectorAll('th'))
                    .find(function(c) { return c._nativeTh === th; });
            }
        }
        if (table.style.tableLayout !== 'fixed') {
            table.querySelectorAll('thead th').forEach(function(t) { t.style.width = t.offsetWidth + 'px'; });
            table.style.tableLayout = 'fixed';
            table.style.minWidth    = 'auto';
            table.style.width       = 'max-content';
        }
        var startX = e.pageX, startW = th.offsetWidth;
        e.target.classList.add('active');
        function onMove(ev) {
            ev.preventDefault();
            var newW = Math.max(40, startW + ev.pageX - startX);
            th.style.width = newW + 'px';
            if (cloneTh) cloneTh.style.width = newW + 'px';
            // Native table's total width changes as columns resize; keep
            // the clone table in sync so its cells line up under the data,
            // and update the matching col element so table-layout:fixed
            // doesn't keep the column at its previous width.
            if (sec && sec._floatingTheadTable) {
                sec._floatingTheadTable.style.width = table.offsetWidth + 'px';
                if (cloneTh) {
                    var cloneIdx = Array.from(cloneTh.parentNode.children).indexOf(cloneTh);
                    var cols = sec._floatingTheadTable.querySelectorAll('col');
                    if (cols[cloneIdx]) cols[cloneIdx].style.width = newW + 'px';
                }
            }
        }
        function onUp() {
            document.removeEventListener('mousemove', onMove);
            document.removeEventListener('mouseup', onUp);
            e.target.classList.remove('active');
            // Final re-sync (overlay position + horizontal-scroll translateX)
            // in case the table width change shifted things.
            if (window._refreshSticky) window._refreshSticky();
        }
        document.addEventListener('mousemove', onMove);
        document.addEventListener('mouseup', onUp);
    });

    // ===== Column reordering via drag-and-drop ============================
    // The th's already carry draggable=true; here we wire the handlers so
    // dragging a column header drops the column into the target's slot. We
    // skip drag when the gesture starts on the filter button or resize
    // handle (those have their own click behaviour) and only allow drops
    // within the same table. The floating-thead clone is rebuilt after a
    // drop so it picks up the new order on the next sticky refresh.
    var _colDragSrc = null;
    function moveColumn(table, fromIdx, toIdx) {
        if (fromIdx === toIdx) return;
        var rows = table.querySelectorAll('tr');
        rows.forEach(function(row) {
            var cells = Array.from(row.children);
            if (fromIdx >= cells.length || toIdx >= cells.length) return;
            var src = cells[fromIdx];
            var dst = cells[toIdx];
            if (fromIdx < toIdx) {
                row.insertBefore(src, dst.nextSibling);
            } else {
                row.insertBefore(src, dst);
            }
        });
        var cg = table.querySelector('colgroup');
        if (cg) {
            var cols = Array.from(cg.children);
            if (fromIdx < cols.length && toIdx < cols.length) {
                if (fromIdx < toIdx) {
                    cg.insertBefore(cols[fromIdx], cols[toIdx].nextSibling);
                } else {
                    cg.insertBefore(cols[fromIdx], cols[toIdx]);
                }
            }
        }
    }
    // Resolves a th (which may be in the native table OR in the floating
    // overlay clone) to the matching native table + th + index. Drag uses
    // this so all reordering operates on the native table even when the
    // user grabs an overlay header.
    function resolveDragTarget(th) {
        if (!th) return null;
        var overlayHost = th.closest('.floating-thead');
        if (overlayHost && overlayHost._originSection) {
            var sec = overlayHost._originSection;
            var nativeTable = sec.querySelector('table');
            if (!nativeTable) return null;
            // The clone only contains visible columns, so position-by-index
            // doesn't translate to the native row anymore. Use the
            // _nativeTh back-reference set when the clone was built.
            var nativeTh = th._nativeTh;
            if (!nativeTh) return null;
            var idx = Array.from(nativeTh.parentNode.children).indexOf(nativeTh);
            return { table: nativeTable, idx: idx, nativeTh: nativeTh, hoverTh: th };
        }
        var table = th.closest('table');
        if (!table) return null;
        return { table: table, idx: Array.from(th.parentNode.children).indexOf(th), nativeTh: th, hoverTh: th };
    }
    document.addEventListener('dragstart', function(e) {
        // Cancel drag when the gesture starts on one of the interactive
        // bits inside the th, otherwise clicking the filter arrow or the
        // resize grip would start a drag instead.
        if (e.target.closest('.col-filter-btn') || (e.target.classList && e.target.classList.contains('col-resize'))) {
            e.preventDefault();
            return;
        }
        var th = e.target.closest('th');
        var info = resolveDragTarget(th);
        if (!info) return;
        _colDragSrc = { table: info.table, idx: info.idx };
        info.hoverTh.classList.add('dragging');
        e.dataTransfer.effectAllowed = 'move';
        try { e.dataTransfer.setData('text/plain', 'col'); } catch (err) {}
    });
    document.addEventListener('dragover', function(e) {
        if (!_colDragSrc) return;
        var th = e.target.closest('th');
        var info = resolveDragTarget(th);
        // Only allow drop within the same native table (whether the user
        // came from the native thead or the overlay clone).
        if (!info || info.table !== _colDragSrc.table) return;
        e.preventDefault();
        e.dataTransfer.dropEffect = 'move';
        document.querySelectorAll('th.drop-target').forEach(function(t) { t.classList.remove('drop-target'); });
        info.hoverTh.classList.add('drop-target');
    });
    document.addEventListener('drop', function(e) {
        if (!_colDragSrc) return;
        var th = e.target.closest('th');
        var info = resolveDragTarget(th);
        if (!info || info.table !== _colDragSrc.table) { _colDragSrc = null; return; }
        e.preventDefault();
        moveColumn(_colDragSrc.table, _colDragSrc.idx, info.idx);
        document.querySelectorAll('th.dragging, th.drop-target').forEach(function(t) {
            t.classList.remove('dragging'); t.classList.remove('drop-target');
        });
        // The clone is captured at first ensureFloatingThead call, so its
        // children are still in the OLD order. Drop it - the next refresh
        // recreates it with the new order.
        var sec = _colDragSrc.table.closest('.section');
        if (sec && sec._floatingThead) {
            sec._floatingThead.remove();
            sec._floatingThead = null;
            sec._floatingTheadTable = null;
        }
        _colDragSrc = null;
        if (window._refreshSticky) window._refreshSticky();
    });
    document.addEventListener('dragend', function() {
        document.querySelectorAll('th.dragging, th.drop-target').forEach(function(t) {
            t.classList.remove('dragging'); t.classList.remove('drop-target');
        });
        _colDragSrc = null;
    });

    // Sidebar resize
    (function() {
        var handle = document.getElementById('sidebarResize');
        if (!handle) return;
        handle.addEventListener('mousedown', function(e) {
            e.preventDefault();
            handle.classList.add('active');
            var startX = e.pageX;
            var startW = parseInt(getComputedStyle(document.body).getPropertyValue('--sidebar-width')) || 260;
            function onMove(ev) {
                ev.preventDefault();
                var newW = Math.max(150, Math.min(600, startW + ev.pageX - startX));
                document.body.style.setProperty('--sidebar-width', newW + 'px');
                handle.style.left = newW + 'px';
            }
            function onUp() {
                document.removeEventListener('mousemove', onMove);
                document.removeEventListener('mouseup', onUp);
                handle.classList.remove('active');
            }
            document.addEventListener('mousemove', onMove);
            document.addEventListener('mouseup', onUp);
        });
    })();

    // ===== V2 section rendering: JSON -> HTML tables =====
    (function renderV2Sections() {
        // Collect unique schemas
        var schemas = {};
        document.querySelectorAll('script.section-schema').forEach(function(el) {
            var id = el.dataset.schemaId;
            if (!schemas[id]) {
                try { schemas[id] = JSON.parse(el.textContent); } catch(e) {}
            }
        });

        // ===== Structured-hashtable rendering (shared by both V2 renderers) ==
        // A dict cell (Zscaler criteria, PAN-OS ecmp, firewall label/description,
        // ...) renders as an elegant KEY: VAL block when it is "shallow": every
        // value is a scalar, an array of scalars, or an array of NAMED objects.
        // Array values render as comma text (scalars) or clickable chips (named
        // objects) - this is what the V1 renderer produced. Only genuinely
        // deep-nested dicts (a value that is itself an object, e.g. PAN-OS
        // protocol { bgp: {...} }) still fall back to a <code> JSON modal.
        function cpValIsShallow(v) {
            if (v === null || typeof v !== 'object') return true;
            if (Array.isArray(v)) {
                return v.every(function(x) {
                    if (x === null || typeof x !== 'object') return true;
                    return x.name !== undefined && Object.keys(x).every(function(k) {
                        return x[k] === null || typeof x[k] !== 'object';
                    });
                });
            }
            return false;
        }
        function cpRenderCritValue(container, v) {
            if (v === null || v === undefined) { return; }
            if (typeof v !== 'object') { container.appendChild(document.createTextNode(String(v))); return; }
            if (Array.isArray(v)) {
                var allScalar = v.every(function(x) { return x === null || typeof x !== 'object'; });
                if (allScalar) {
                    container.appendChild(document.createTextNode(
                        v.filter(function(x) { return x !== null && x !== ''; }).join(', ')));
                } else {
                    v.forEach(function(o, i) {
                        if (i > 0) container.appendChild(document.createTextNode(', '));
                        if (o && o.name !== undefined) {
                            var a = document.createElement('a');
                            a.href = '#'; a.className = 'obj-link';
                            a.dataset.name = o.name; a.textContent = o.name;
                            container.appendChild(a);
                        } else {
                            container.appendChild(document.createTextNode(String(o)));
                        }
                    });
                }
            } else {
                var code = document.createElement('code');
                code.textContent = JSON.stringify(v);
                container.appendChild(code);
            }
        }
        function cpRenderDictKV(td, parsed) {
            Object.keys(parsed).forEach(function(key, idx) {
                if (idx > 0) { var sep = document.createElement('div'); sep.className = 'crit-sep'; td.appendChild(sep); }
                var lbl = document.createElement('span'); lbl.className = 'crit-label'; lbl.textContent = key;
                td.appendChild(lbl);
                td.appendChild(document.createTextNode(' '));
                var valSpan = document.createElement('span');
                cpRenderCritValue(valSpan, parsed[key]);
                td.appendChild(valSpan);
                td.appendChild(document.createElement('br'));
            });
        }

        document.querySelectorAll('.section.section-v2').forEach(function(sec) {
            var schemaId = sec.dataset.schema;
            var nameProp = sec.dataset.nameProp || 'name';
            var schema = schemas[schemaId];
            if (!schema) return;

            var dataEl = sec.querySelector('script.section-data');
            if (!dataEl) return;
            var rows;
            try { rows = JSON.parse(dataEl.textContent); } catch(e) { return; }

            var container = sec.querySelector('.table-container');
            if (!container) return;

            // Build table
            var tbl = document.createElement('table');
            tbl.id = container.id;
            container.removeAttribute('id');

            // thead
            var thead = document.createElement('thead');
            var headTr = document.createElement('tr');
            schema.forEach(function(col) {
                var th = document.createElement('th');
                th.draggable = true;
                th.dataset.col = col.c;
                th.innerHTML = col.l + "<button class='col-filter-btn' title='Filter'>&#9662;</button><span class='col-resize'></span>";
                if (col.h) th.style.display = 'none';
                headTr.appendChild(th);
            });
            thead.appendChild(headTr);
            tbl.appendChild(thead);

            // Hidden column indices and linkable column definitions
            var hiddenIdx = [];
            var linkDefs = {};  // index -> true (unconditional) or {col, pat, colIdx} (conditional)
            var htmlCols = {};  // index -> true for columns whose value should be injected as raw HTML
            var jsonCols = {};  // index -> true for columns declared -JsonColumns (render as clickable JSON <code>)
            schema.forEach(function(col, i) {
                if (col.h) hiddenIdx.push(i);
                if (col.html) htmlCols[i] = true;
                if (col.json) jsonCols[i] = true;
                if (col.lk === 1) {
                    linkDefs[i] = true;
                } else if (col.lk && typeof col.lk === 'object') {
                    // Conditional: find the index of the condition column
                    var condColIdx = -1;
                    schema.forEach(function(c, j) { if (c.c === col.lk.col) condColIdx = j; });
                    linkDefs[i] = { colIdx: condColIdx, pat: col.lk.pat };
                }
            });

            // Helper: wildcard match (supports * anywhere)
            function wildcardMatch(str, pattern) {
                if (!pattern || !str) return false;
                var esc = pattern.replace(/[.+^{}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.');
                var re = new RegExp('^' + esc + '$', 'i');
                return re.test(str);
            }

            // tbody
            var tbody = document.createElement('tbody');
            rows.forEach(function(row) {
                var tr = document.createElement('tr');
                if (row.n) tr.dataset.name = row.n;
                var cls = [];
                if (row.f && row.f.indexOf('d') >= 0) cls.push('disabled-rule');
                if (row.f && row.f.indexOf('i') >= 0) cls.push('inherited-row');
                if (cls.length) tr.className = cls.join(' ');

                row.r.forEach(function(val, i) {
                    var td = document.createElement('td');
                    if (hiddenIdx.indexOf(i) >= 0) td.style.display = 'none';

                    if (val === null || val === undefined) {
                        td.textContent = '';
                    // HTML pass-through: column declared via
                    // -HtmlColumns. Skip the obj-link / JSON / chip
                    // pipeline entirely and inject the value as raw
                    // markup so <A HREF="...">, <P>, <BR>, etc.
                    // render correctly. Trust the upstream source.
                    } else if (htmlCols[i]) {
                        td.innerHTML = String(val);
                    // JSON pass-through: column declared via -JsonColumns.
                    // The value is structured data emitted as raw JSON;
                    // render it as a truncated, clickable <code> chip that
                    // the JSON-modal handler expands on click. Explicit
                    // declaration means no content-type guessing here.
                    } else if (jsonCols[i]) {
                        var codeJ = document.createElement('code');
                        codeJ.textContent = String(val);
                        td.appendChild(codeJ);
                    } else if (typeof val === 'boolean') {
                        td.textContent = val.toString();
                    } else if (typeof val === 'number') {
                        // Numbers can be linkable too (e.g. a ProcessId column
                        // pointing at the process row keyed on that PID). The
                        // string branch below owns the obj-link logic, so mirror
                        // the unconditional/conditional check here rather than
                        // stringifying upstream (which would lose numeric sort).
                        var ldNum = linkDefs[i];
                        var isLinkNum = ldNum === true;
                        if (!isLinkNum && ldNum && ldNum.colIdx >= 0) {
                            var cvNum = row.r[ldNum.colIdx];
                            isLinkNum = cvNum && wildcardMatch(String(cvNum), ldNum.pat);
                        }
                        if (isLinkNum) {
                            var aNum = document.createElement('a');
                            aNum.href = '#'; aNum.className = 'obj-link';
                            aNum.dataset.name = String(val); aNum.textContent = String(val);
                            td.appendChild(aNum);
                        } else {
                            td.textContent = val;
                        }
                    } else if (typeof val === 'string') {
                        // Linkable column: check if unconditional or conditional
                        var ld = linkDefs[i];
                        var isLink = false;
                        if (ld === true) {
                            isLink = true;
                        } else if (ld && ld.colIdx >= 0) {
                            var condVal = row.r[ld.colIdx];
                            isLink = condVal && wildcardMatch(String(condVal), ld.pat);
                        }

                        // JSON detection comes BEFORE the plain-linkable
                        // branch. A column can be linkable AND carry a
                        // JSON-marshalled array of scalars (e.g. SCCM
                        // primaryUsers / primaryDevices) - checking
                        // isLink first turned the whole JSON literal
                        // into a single chip displaying raw [\"...\"].
                        // We attempt the parse first; the array-of-scalars
                        // branch inside then honors linkDefs[i] to emit
                        // per-element chips. Only when parsing fails or
                        // the string doesn't look like JSON do we fall
                        // through to the plain-linkable / plain-text
                        // branch.
                        var rendered = false;
                        if (val.length > 1 && (val[0] === '{' || val[0] === '[')) {
                            try {
                                var parsed = JSON.parse(val);
                                rendered = true;
                                // Array of scalars -> plain text join.
                                // Lists where the producer passed raw
                                // strings/numbers (no .name wrapper)
                                // render as static text instead of
                                // chips with empty obj-link navigation.
                                if (Array.isArray(parsed) && parsed.length > 0 && parsed.every(function(v) { return v === null || typeof v !== 'object'; })) {
                                    // Array of scalars: plain text join
                                    // by default. When the column is
                                    // declared LinkableColumns by the
                                    // caller (linkDefs[i]===true), each
                                    // scalar becomes an obj-link chip
                                    // so clicks navigate to the matching
                                    // tr[data-name="..."] row, just like
                                    // the array-of-{name} case.
                                    if (linkDefs[i] === true) {
                                        parsed.forEach(function(v, idx) {
                                            if (idx > 0) td.appendChild(document.createTextNode(', '));
                                            if (v === null || v === '') return;
                                            var a = document.createElement('a');
                                            a.href = '#';
                                            a.className = 'obj-link';
                                            a.dataset.name = String(v);
                                            a.textContent = String(v);
                                            td.appendChild(a);
                                        });
                                    } else {
                                        td.textContent = parsed.join(', ');
                                    }
                                // Array of objects with .name -> render as clickable links
                                } else if (Array.isArray(parsed) && parsed.length > 0 && parsed[0] && parsed[0].name !== undefined) {
                                    parsed.forEach(function(obj, idx) {
                                        if (idx > 0) td.appendChild(document.createTextNode(', '));
                                        var a = document.createElement('a');
                                        a.href = '#';
                                        a.className = 'obj-link';
                                        a.dataset.name = obj.name;
                                        a.textContent = obj.name;
                                        td.appendChild(a);
                                    });
                                // Single object with .name -> chip for
                                // navigation when it's a flat
                                // reference, OR <code> + JSON modal
                                // when the .name comes with nested
                                // sub-objects (data object that
                                // happens to have a name, e.g. a
                                // Qualys Cloud Agent profile).
                                } else if (!Array.isArray(parsed) && parsed.name !== undefined) {
                                    var hasNestedN = Object.values(parsed).some(function(v) {
                                        return v !== null && typeof v === 'object';
                                    });
                                    if (hasNestedN) {
                                        var codeN = document.createElement('code');
                                        codeN.textContent = val;
                                        td.appendChild(codeN);
                                    } else {
                                        var a = document.createElement('a');
                                        a.href = '#';
                                        a.className = 'obj-link';
                                        a.dataset.name = parsed.name;
                                        a.textContent = parsed.name;
                                        td.appendChild(a);
                                    }
                                // Object: flat key/value -> structured
                                // KEY: VAL display (Zscaler criteria
                                // style). Deeply nested -> <code> that
                                // the JSON modal click handler picks up.
                                } else if (!Array.isArray(parsed) && typeof parsed === 'object') {
                                    // Shallow dict -> KEY: VAL with per-value
                                    // rendering (chips for named-object arrays,
                                    // text for scalar arrays); deep -> <code>.
                                    if (Object.keys(parsed).length > 0 && Object.values(parsed).every(cpValIsShallow)) {
                                        cpRenderDictKV(td, parsed);
                                    } else {
                                        var code = document.createElement('code');
                                        code.textContent = val;
                                        td.appendChild(code);
                                    }
                                } else {
                                    var code = document.createElement('code');
                                    code.textContent = val;
                                    td.appendChild(code);
                                }
                            } catch(e) {
                                // JSON parse failed - the string is not
                                // structured data after all. rendered
                                // stays false so the fallback handles it.
                            }
                        }

                        if (!rendered) {
                            if (isLink && val) {
                                var a = document.createElement('a');
                                a.href = '#';
                                a.className = 'obj-link';
                                a.dataset.name = val;
                                a.textContent = val;
                                td.appendChild(a);
                            } else {
                                if (val.indexOf('\n') !== -1) td.style.whiteSpace = 'pre-line';
                                td.textContent = val;
                            }
                        }
                    } else {
                        var s = String(val);
                        if (s.indexOf('\n') !== -1) td.style.whiteSpace = 'pre-line';
                        td.textContent = s;
                    }
                    tr.appendChild(td);
                });
                tbody.appendChild(tr);
            });
            tbl.appendChild(tbody);
            container.appendChild(tbl);

            // Wire up row-filter checkboxes (predefined filters above the table)
            applyRowFilters(sec, tbl);

            // Remove parsed JSON scripts to free memory
            dataEl.remove();
        });

        // Apply / re-apply row filter checkboxes for a given section.
        // Each checkbox carries a data-hide-flag attribute matching the row
        // flag character ('d' for disabled, 'i' for inherited). When checked,
        // every <tr> bearing the matching CSS class gets .row-filter-hidden.
        function applyRowFilters(sec, tbl) {
            var filterBox = sec.querySelector('.section-row-filters');
            if (!filterBox || !tbl) return;
            var cbs = filterBox.querySelectorAll('input.row-filter-cb');
            if (!cbs.length) return;
            function flagToClass(flag) {
                if (flag === 'd') return 'disabled-rule';
                if (flag === 'i') return 'inherited-row';
                return null;
            }
            function refresh() {
                // Reset
                tbl.querySelectorAll('tr.row-filter-hidden').forEach(function(tr) {
                    tr.classList.remove('row-filter-hidden');
                });
                // Apply each active filter
                cbs.forEach(function(cb) {
                    if (!cb.checked) return;
                    var cls = flagToClass(cb.dataset.hideFlag);
                    if (!cls) return;
                    tbl.querySelectorAll('tr.' + cls).forEach(function(tr) {
                        tr.classList.add('row-filter-hidden');
                    });
                });
                updateSectionBadge(sec);
            }
            cbs.forEach(function(cb) { cb.addEventListener('change', refresh); });
            refresh();
        }
        // Expose for the dynamic loader below
        window.applyRowFilters = applyRowFilters;

        // Expose renderV2 for dynamically loaded external sections
        window.renderV2InContainer = function(container) {
            var schemas = {};
            container.querySelectorAll('script.section-schema').forEach(function(el) {
                var id = el.dataset.schemaId;
                if (!schemas[id]) { try { schemas[id] = JSON.parse(el.textContent); } catch(e) {} }
            });
            container.querySelectorAll('.section.section-v2').forEach(function(sec) {
                if (sec.querySelector('table')) return; // Already rendered
                var schemaId = sec.dataset.schema;
                var schema = schemas[schemaId];
                if (!schema) return;
                var dataEl = sec.querySelector('script.section-data');
                if (!dataEl) return;
                var rows;
                try { rows = JSON.parse(dataEl.textContent); } catch(e) { return; }
                var cont = sec.querySelector('.table-container');
                if (!cont) return;

                var tbl = document.createElement('table');
                tbl.id = cont.id; cont.removeAttribute('id');
                var thead = document.createElement('thead');
                var headTr = document.createElement('tr');
                var hiddenIdx = [], linkDefs = {}, htmlCols = {}, jsonCols = {};
                schema.forEach(function(col, i) {
                    var th = document.createElement('th');
                    th.draggable = true; th.dataset.col = col.c;
                    th.innerHTML = col.l + "<button class='col-filter-btn' title='Filter'>&#9662;</button><span class='col-resize'></span>";
                    if (col.h) { th.style.display = 'none'; hiddenIdx.push(i); }
                    if (col.html) htmlCols[i] = true;
                    if (col.json) jsonCols[i] = true;
                    if (col.lk === 1) linkDefs[i] = true;
                    else if (col.lk && typeof col.lk === 'object') {
                        var ci = -1; schema.forEach(function(c,j){ if(c.c===col.lk.col) ci=j; });
                        linkDefs[i] = {colIdx:ci, pat:col.lk.pat};
                    }
                    headTr.appendChild(th);
                });
                thead.appendChild(headTr); tbl.appendChild(thead);

                var tbody = document.createElement('tbody');
                rows.forEach(function(row) {
                    var tr = document.createElement('tr');
                    if (row.n) tr.dataset.name = row.n;
                    var cls = [];
                if (row.f && row.f.indexOf('d') >= 0) cls.push('disabled-rule');
                if (row.f && row.f.indexOf('i') >= 0) cls.push('inherited-row');
                if (cls.length) tr.className = cls.join(' ');
                    row.r.forEach(function(val, i) {
                        var td = document.createElement('td');
                        if (hiddenIdx.indexOf(i) >= 0) td.style.display = 'none';
                        if (val === null || val === undefined) td.textContent = '';
                        else if (htmlCols[i]) td.innerHTML = String(val);
                        else if (jsonCols[i]) { var cj = document.createElement('code'); cj.textContent = String(val); td.appendChild(cj); }
                        else if (typeof val === 'string' && val.length > 1 && (val[0]==='{' || val[0]==='[')) {
                            try {
                                var p = JSON.parse(val);
                                if (Array.isArray(p) && p.length > 0 && p.every(function(v){ return v === null || typeof v !== 'object'; })) {
                                    if (linkDefs[i] === true) {
                                        p.forEach(function(v,idx){ if(idx>0) td.appendChild(document.createTextNode(', ')); if(v===null||v==='') return; var a=document.createElement('a'); a.href='#'; a.className='obj-link'; a.dataset.name=String(v); a.textContent=String(v); td.appendChild(a); });
                                    } else {
                                        td.textContent = p.join(', ');
                                    }
                                } else if (Array.isArray(p) && p.length>0 && p[0] && p[0].name!==undefined) {
                                    p.forEach(function(o,idx){ if(idx>0) td.appendChild(document.createTextNode(', ')); var a=document.createElement('a'); a.href='#'; a.className='obj-link'; a.dataset.name=o.name; a.textContent=o.name; td.appendChild(a); });
                                } else if (!Array.isArray(p) && typeof p==='object' && p.name!==undefined) {
                                    var hasNp = Object.values(p).some(function(v){ return v !== null && typeof v === 'object'; });
                                    if (hasNp) { var cN=document.createElement('code');cN.textContent=val;td.appendChild(cN); }
                                    else { var a=document.createElement('a'); a.href='#'; a.className='obj-link'; a.dataset.name=p.name; a.textContent=p.name; td.appendChild(a); }
                                } else if (!Array.isArray(p) && typeof p==='object') {
                                    if (Object.keys(p).length > 0 && Object.values(p).every(cpValIsShallow)) { cpRenderDictKV(td, p); }
                                    else { var c=document.createElement('code');c.textContent=val;td.appendChild(c); }
                                } else { var c=document.createElement('code');c.textContent=val;td.appendChild(c); }
                            } catch(e) { td.textContent = val; }
                        } else { td.textContent = val == null ? '' : String(val); }
                        tr.appendChild(td);
                    });
                    tbody.appendChild(tr);
                });
                tbl.appendChild(tbody); cont.appendChild(tbl);
                if (window.applyRowFilters) { window.applyRowFilters(sec, tbl); }
                dataEl.remove();
            });
        };
    })();

    showTab(tabs[0]);

    // ===== Sticky-stack offsets ============================================
    // Section-title and row-filters are position:sticky during page scroll.
    // We stack them by setting each one's `top` to the height of everything
    // above. The actual column-header sticky is handled separately by
    // updateFloatingTheads, which renders a clone overlay outside the
    // table-container so it isn't constrained by its overflow context.
    function recomputeStickyOffsets() {
        var topbarH = 48;
        document.querySelectorAll('.section').forEach(function(sec) {
            var title   = sec.querySelector('.section-title');
            var filters = sec.querySelector('.section-row-filters');
            var offset  = topbarH;
            if (title) {
                title.style.top = offset + 'px';
                offset += title.offsetHeight;
            }
            if (filters) {
                filters.style.top = offset + 'px';
            }
            // Cache the computed sticky top for this section, so the floating
            // thead overlay knows where to pin itself.
            sec._stickyTop = topbarH + (title ? title.offsetHeight : 0) + (filters ? filters.offsetHeight : 0);
        });
    }

    // ===== Floating thead overlay ==========================================
    // CSS position:sticky on the native thead can't stick to the viewport
    // when its table-container has overflow-x:auto (which we need for wide
    // tables): the container becomes the sticky scrolling ancestor and the
    // thead sticks relative to it instead of the page. We sidestep that by
    // cloning the thead into a position:fixed overlay attached to <body>,
    // pinned at the sticky top during page scroll, with horizontal scroll
    // and column widths kept in sync with the native table.
    function ensureFloatingThead(sec) {
        var container = sec.querySelector('.table-container');
        var table = container ? container.querySelector('table') : null;
        var thead = table ? table.querySelector('thead') : null;
        if (!container || !table || !thead) return null;
        // Always rebuild from the current native thead. Caching was fragile:
        // any stale inline style on a cached cloneTh (display:none from a
        // previous hide, a stray width:0, etc.) would survive subsequent
        // syncs and leak into the rendered overlay. Recreating is cheap
        // because this function only runs when updateFloatingTheads decides
        // the overlay should be visible.
        if (sec._floatingThead) sec._floatingThead.remove();
        var overlay = document.createElement('div');
        overlay.className = 'floating-thead';
        var cloneTable = document.createElement('table');
        // Build the clone with ONLY the visible columns. Putting hidden
        // cells in (display:none) doesn't just hide them visually - it
        // pulls them out of the row's flow, so the remaining cells slide
        // left into earlier column positions and end up landing on the
        // wrong col widths in the colgroup. Skipping them here keeps the
        // 1:1 col/th mapping intact. Each cloneTh keeps a back-reference
        // (_nativeTh) to its origin so the click/drag/resize handlers can
        // map it back to the right native column even when indices differ.
        var cloneThead = document.createElement('thead');
        var cloneTr = document.createElement('tr');
        var origRow = thead.querySelector('tr');
        if (origRow) {
            Array.from(origRow.children).forEach(function(origTh) {
                if (origTh.style.display === 'none') return;
                var cloneTh = origTh.cloneNode(true);
                cloneTh._nativeTh = origTh;
                cloneTr.appendChild(cloneTh);
            });
        }
        cloneThead.appendChild(cloneTr);
        cloneTable.appendChild(cloneThead);
        overlay.appendChild(cloneTable);
        document.body.appendChild(overlay);
        // Back-reference so the document-level click handler can resolve a
        // click on the overlay's filter button to the native section's th.
        overlay._originSection = sec;
        sec._floatingThead = overlay;
        sec._floatingTheadTable = cloneTable;
        // Re-sync horizontal scroll when the user scrolls the table
        // container; the overlay's translateX has to follow. The listener
        // is attached only once per section to avoid stacking duplicates
        // on each rebuild.
        if (!sec._floatingScrollHooked) {
            container.addEventListener('scroll', updateFloatingTheads);
            sec._floatingScrollHooked = true;
        }
        return overlay;
    }

    function updateFloatingTheads() {
        document.querySelectorAll('.section').forEach(function(sec) {
            // Hidden sections (inactive tab / filtered out) don't get an
            // overlay; collapsing the overlay too if one already exists.
            if (sec.classList.contains('hidden')) {
                if (sec._floatingThead) sec._floatingThead.style.display = 'none';
                return;
            }
            var container = sec.querySelector('.table-container');
            var table = container ? container.querySelector('table') : null;
            var thead = table ? table.querySelector('thead') : null;
            if (!container || !table || !thead) return;
            var overlay = ensureFloatingThead(sec);
            if (!overlay) return;
            var cloneTable = sec._floatingTheadTable;
            var stickyTop = sec._stickyTop || 92;
            var theadHeight = thead.offsetHeight;
            var containerRect = container.getBoundingClientRect();
            // Show only when the container straddles the sticky line: its
            // top is above (already scrolled past), and its bottom is still
            // below (more rows to show).
            var shouldShow = containerRect.top < stickyTop
                          && containerRect.bottom > stickyTop + theadHeight;
            if (!shouldShow) {
                overlay.style.display = 'none';
                return;
            }
            overlay.style.display = 'block';
            overlay.style.top    = stickyTop + 'px';
            overlay.style.left   = containerRect.left + 'px';
            overlay.style.width  = containerRect.width + 'px';
            // Snapshot the native column widths with sub-pixel precision -
            // offsetWidth (integer) accumulates rounding errors that show
            // up as a visible drift across many columns. We only measure
            // the VISIBLE native columns, since the clone only contains
            // those (hidden columns are filtered out in ensureFloatingThead).
            var origThs = Array.from(thead.querySelectorAll('th')).filter(function(o) {
                return o.style.display !== 'none';
            });
            var widths = origThs.map(function(o) { return o.getBoundingClientRect().width; });
            var totalW = widths.reduce(function(s, w) { return s + w; }, 0);
            // Express widths via <colgroup><col> rather than per-th inline
            // styles. col widths are the most-reliable cross-browser way to
            // pin column sizes in a table - they take precedence over the
            // browser's auto-distribution under both 'auto' and 'fixed'
            // layouts, so a stray `min-width: 100%` further up the cascade
            // can't redistribute the surplus space across our columns.
            var existingCG = cloneTable.querySelector('colgroup');
            if (existingCG) existingCG.remove();
            var cg = document.createElement('colgroup');
            widths.forEach(function(w) {
                var col = document.createElement('col');
                col.style.width = w + 'px';
                cg.appendChild(col);
            });
            cloneTable.insertBefore(cg, cloneTable.firstChild);
            cloneTable.style.width = totalW + 'px';
            // Follow the table-container's internal horizontal scroll.
            cloneTable.style.transform = 'translateX(' + (-container.scrollLeft) + 'px)';
        });
    }

    // ===== Window-resize rebalance =========================================
    // Once a table has been switched to fixed layout (after a column resize),
    // it stays at its explicit per-column widths and won't grow back to fill
    // the container when the window enlarges. This restores responsiveness:
    // if the container is wider than the table's current total, we scale
    // every column proportionally to fill the available space - preserving
    // the relative ratios the user set during their resize gestures.
    function rebalanceFixedTables() {
        document.querySelectorAll('table').forEach(function(tbl) {
            if (tbl.style.tableLayout !== 'fixed') return;
            var container = tbl.parentElement;
            if (!container) return;
            var availW = container.clientWidth;
            var ths = Array.from(tbl.querySelectorAll('thead th'));
            if (ths.length === 0) return;
            var currentSum = ths.reduce(function(s, th) {
                return s + parseFloat(th.style.width) || th.offsetWidth;
            }, 0);
            if (currentSum > 0 && currentSum < availW - 1) {
                var ratio = availW / currentSum;
                ths.forEach(function(th) {
                    var w = parseFloat(th.style.width) || th.offsetWidth;
                    th.style.width = Math.floor(w * ratio) + 'px';
                });
            }
        });
    }

    // Debounced resize handler - sticky offsets and table widths both depend
    // on container/viewport dimensions, so we recompute everything in one
    // pass (and refresh the floating thead overlay positions too).
    var _resizeDebounce;
    window.addEventListener('resize', function() {
        clearTimeout(_resizeDebounce);
        _resizeDebounce = setTimeout(function() {
            recomputeStickyOffsets();
            rebalanceFixedTables();
            updateFloatingTheads();
        }, 100);
    });

    // Page-scroll: keep the floating thead overlays in sync with where each
    // section is on screen.
    window.addEventListener('scroll', updateFloatingTheads, { passive: true });

    // Initial pass once the dynamic V2 tables have been rendered (showTab has
    // run and laid them out). The 0ms timeout pushes the work to the next
    // task so the browser has a chance to paint first.
    setTimeout(function() {
        recomputeStickyOffsets();
        updateFloatingTheads();
    }, 0);

    // Expose so showTab / applyFilter can refresh on tab change too.
    window._refreshSticky = function() {
        recomputeStickyOffsets();
        updateFloatingTheads();
    };
})();
</script>
<script>
$sPSHighlighterJS
</script>
</body>
</html>
"@

    # Write using StreamWriter, streaming section files instead of holding all in memory
    $aParts = $sHTML -split '__SECTIONS_PLACEHOLDER__', 2
    $oWriter = [System.IO.StreamWriter]::new($FilePath, $false, [System.Text.Encoding]::UTF8)
    try {
        $oWriter.Write($aParts[0])

        # Write inline sections HTML if provided
        if ($SectionsHTML) {
            $oWriter.Write($SectionsHTML)
        }

        # Stream temp section files
        foreach ($sTempFile in $SectionFiles) {
            if ($sTempFile -and (Test-Path $sTempFile)) {
                $oReader = [System.IO.StreamReader]::new($sTempFile, [System.Text.Encoding]::UTF8)
                try {
                    while (-not $oReader.EndOfStream) {
                        $oWriter.WriteLine($oReader.ReadLine())
                    }
                } finally {
                    $oReader.Close()
                }
                Remove-Item $sTempFile -Force -ErrorAction SilentlyContinue
            }
        }

        if ($aParts.Count -gt 1) {
            $oWriter.Write($aParts[1])
        }
    } finally {
        $oWriter.Close()
    }

    return Get-Item $FilePath
}
