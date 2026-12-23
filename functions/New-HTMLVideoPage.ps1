function New-HTMLVideoPage {
    <#
    .SYNOPSIS
        Wraps a video file into a minimal standalone HTML page with metadata.

    .DESCRIPTION
        Generates a self-contained HTML page that shows a metadata header at the
        top and plays the referenced video below. Designed to be registered as an
        ExternalSection of a New-HTMLReport: clicking the sidebar entry loads this
        page in the report's iframe.

        The page references the video via a relative <video src="..."> attribute,
        so the HTML wrapper and the video file must live in the same folder
        (typically "<basename>_items/videos/<app>/").

    .PARAMETER VideoFile
        Filename of the video file (relative to the same folder as -FilePath).

    .PARAMETER Title
        Page title (browser tab + first line of the header).

    .PARAMETER Subtitle
        Optional secondary line displayed next to the title.

    .PARAMETER Metadata
        Optional [ordered] hashtable of key/value pairs displayed as
        "<b>key:</b> value" entries under the title. Insertion order is preserved
        when an ordered hashtable is passed.

    .PARAMETER AccentColor
        CSS accent color for the header underline. Default: "#f06a35".

    .PARAMETER NavColor
        CSS background color for the header bar. Default: "#0a2540".

    .PARAMETER FilePath
        Output HTML file path.

    .OUTPUTS
        [System.IO.FileInfo] The generated HTML file.

    .EXAMPLE
        $hMeta = [ordered]@{
            'Start'      = '2026-05-10 14:30:00'
            'Rep'        = 'jdoe'
            'Customer'   = 'admin'
            'Host'       = 'FRS01ECM01'
            'Jump group' = 'OpenText'
        }
        New-HTMLVideoPage -VideoFile "abc_20260510-143000.webm" `
            -Title "OpenText - abc123" -Metadata $hMeta `
            -AccentColor "#d32f2f" -NavColor "#0a2540" `
            -FilePath "C:\Exports\report_items\videos\OpenText\abc123.html"

    .NOTES
        Author  : Loïc Ade
        Version : 1.0.0
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)]
        [string]$VideoFile,

        [Parameter(Mandatory)]
        [string]$Title,

        [string]$Subtitle,

        [object]$Metadata,

        [string]$AccentColor = "#f06a35",

        [string]$NavColor = "#0a2540",

        [Parameter(Mandatory)]
        [string]$FilePath
    )

    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue

    $sEncTitle = [System.Web.HttpUtility]::HtmlEncode($Title)
    $sEncSub   = if ($Subtitle) { [System.Web.HttpUtility]::HtmlEncode($Subtitle) } else { "" }
    $sEncFile  = [System.Web.HttpUtility]::HtmlEncode($VideoFile)

    $sMetaHtml = ""
    if ($Metadata) {
        # Preserve ordered hashtable order; sort plain hashtable for stable output.
        $oKeys = if ($Metadata -is [System.Collections.Specialized.OrderedDictionary]) {
            $Metadata.Keys
        } elseif ($Metadata -is [hashtable]) {
            $Metadata.Keys | Sort-Object
        } else {
            @()
        }
        $aSpans = @()
        foreach ($sKey in $oKeys) {
            $sV = "$($Metadata[$sKey])"
            if (-not $sV) { continue }
            $sEncK = [System.Web.HttpUtility]::HtmlEncode($sKey)
            $sEncV = [System.Web.HttpUtility]::HtmlEncode($sV)
            $aSpans += "<span><b>${sEncK}:</b> $sEncV</span>"
        }
        if ($aSpans.Count -gt 0) {
            $sMetaHtml = '<div class="meta">' + ($aSpans -join "") + '</div>'
        }
    }

    $sSubtitleHtml = if ($sEncSub) { " $sEncSub" } else { "" }

    $sHTML = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>$sEncTitle</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  html, body { height: 100%; }
  body { background: #1a1a1a; color: #e0e0e0; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; display: flex; flex-direction: column; overflow: hidden; }
  .info { padding: 10px 14px; background: $NavColor; color: #fff; font-size: 13px; border-bottom: 2px solid $AccentColor; flex: 0 0 auto; }
  .info strong { color: #fff; margin-right: 8px; font-size: 14px; }
  .info .meta { display: block; margin-top: 4px; opacity: 0.85; font-size: 12px; }
  .info .meta span { display: inline-block; margin-right: 14px; }
  .info .meta b { color: #ffa726; font-weight: 500; margin-right: 4px; }
  .player-wrap { position: relative; flex: 1 1 auto; min-height: 0; display: flex; }
  .player-wrap video { width: 100%; height: 100%; background: #000; display: block; }
  .play-overlay {
    position: absolute; top: 50%; left: 50%;
    transform: translate(-50%, -50%);
    width: 96px; height: 96px;
    border-radius: 50%;
    background: rgba(0, 0, 0, 0.55);
    border: 3px solid rgba(255, 255, 255, 0.85);
    color: #fff;
    cursor: pointer;
    display: flex; align-items: center; justify-content: center;
    transition: background 0.15s ease, transform 0.15s ease, opacity 0.15s ease;
    z-index: 2;
  }
  .play-overlay svg { fill: currentColor; margin-left: 6px; }
  .play-overlay:hover {
    background: $AccentColor;
    transform: translate(-50%, -50%) scale(1.1);
  }
  .player-wrap.playing .play-overlay {
    opacity: 0;
    pointer-events: none;
  }
</style>
</head>
<body>
<div class="info">
  <strong>$sEncTitle</strong>$sSubtitleHtml
  $sMetaHtml
</div>
<div class="player-wrap">
  <video id="vid" controls preload="metadata" src="$sEncFile">Your browser does not support the video tag.</video>
  <button class="play-overlay" type="button" aria-label="Play">
    <svg viewBox="0 0 24 24" width="48" height="48"><path d="M8 5v14l11-7z"/></svg>
  </button>
</div>
<script>
(function() {
  var v    = document.getElementById('vid');
  var wrap = v.parentNode;
  var btn  = wrap.querySelector('.play-overlay');
  function update() {
    wrap.classList.toggle('playing', !v.paused && !v.ended);
  }
  v.addEventListener('play',  update);
  v.addEventListener('pause', update);
  v.addEventListener('ended', update);
  btn.addEventListener('click', function() { v.play(); });
})();
</script>
</body>
</html>
"@

    [System.IO.File]::WriteAllText($FilePath, $sHTML, [System.Text.UTF8Encoding]::new($false))
    return Get-Item $FilePath
}
