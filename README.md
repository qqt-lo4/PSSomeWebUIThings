# PSSomeWebUIThings

A PowerShell module for building standalone, interactive HTML reports: a tabbed UI shell with sidebar and context selector, client-side sortable/filterable tables, detail sections with embedded code, iframe and video pages. Reports are self-contained and work offline from `file://`.

## Features

### Report shell (2 functions)

| Function | Description |
|----------|-------------|
| `New-HTMLReport` | Assembles a complete HTML report: top navigation bar, tabs (overflow dropdown with filter when they do not fit), sidebar with context selector and categories, and all interactive JavaScript (column management, CSV export, filters, JSON viewer, object links, column resize/reorder) |
| `New-HTMLDebugReport` | Generates a sample report exercising the main rendering scenarios (numeric/date/string columns, long and wide tables, links, empty sections) to iterate on UI features |

### Sections (4 functions)

| Function | Description |
|----------|-------------|
| `ConvertTo-HTMLSectionV2` | Converts objects into a JSON-backed section rendered client-side, with deduplicated column schemas (much smaller output than V1) |
| `ConvertTo-HTMLSection` | Converts objects into a collapsible section with a server-rendered table (V1: badges, CSV export, column manager, password masking, linkable properties) |
| `ConvertTo-HTMLDetailSection` | Builds a free-form section from declarative blocks: metadata header, sub-tables, collapsible code blocks and text paragraphs |
| `ConvertTo-HTMLIFrameSection` | Builds a section embedding another HTML file in an iframe, inline among the regular sections of a tab |

### Standalone pages (2 functions)

| Function | Description |
|----------|-------------|
| `New-HTMLStandalonePage` | Wraps a V2 section file into a minimal standalone HTML page (for iframes or direct viewing) |
| `New-HTMLVideoPage` | Wraps a video file into a standalone page with a metadata header, usable as an external section of a report |

### Helpers (2 functions)

| Function | Description |
|----------|-------------|
| `Resolve-HTMLPropertyValue` | Converts a property value into HTML for a table cell (nested objects as JSON, arrays as links, password masking) |
| `Invoke-SafeExportQuery` | Calls a data-collection function with error handling and always returns an array, unwrapping paginated API results |

## Requirements

- **PowerShell** 5.1 or later
- **System.Web** assembly (for HTML encoding, loaded automatically)

## Installation

```powershell
# Clone or copy the module to a PowerShell module path
Copy-Item -Path ".\PSSomeWebUIThings" -Destination "$env:USERPROFILE\Documents\PowerShell\Modules\PSSomeWebUIThings" -Recurse

# Or import directly
Import-Module ".\PSSomeWebUIThings\PSSomeWebUIThings.psd1"
```

## Quick Start

### Build a report from objects
```powershell
$services  = Get-Service | Select-Object Name, DisplayName, Status, StartType
$processes = Get-Process | Select-Object Name, Id, CPU, WorkingSet

# Each section is written to a temp file; its path is returned
$sections = @(
    ConvertTo-HTMLSectionV2 -Title "Services"  -Id "sec_services"  -Data $services  -Tab "system" -NameProperty "Name"
    ConvertTo-HTMLSectionV2 -Title "Processes" -Id "sec_processes" -Data $processes -Tab "system" -NameProperty "Name"
)

New-HTMLReport -Title "System inventory" -Brand "Inventory" -DeviceInfo $env:COMPUTERNAME `
    -Tabs @("system") -SectionFiles $sections -FilePath "C:\Temp\Inventory.html"
```

### Show a check with its scripts
```powershell
ConvertTo-HTMLDetailSection -Title 'Check: free disk space' -Id 'sec_42' -Tab 'ci-detail' -Blocks @(
    @{ Type='header'; Items=@(
        @{ Label='Severity';   Value='Critical' }
        @{ Label='Runs every'; Value='1 day' }
    )}
    @{ Type='code'; Title='Discovery script';   Language='PowerShell'; Body=$discoveryScript;   Accent='primary' }
    @{ Type='code'; Title='Remediation script'; Language='PowerShell'; Body=$remediationScript; Accent='danger'; Open=$true }
)
```

### Try the UI with sample data
```powershell
New-HTMLDebugReport -FolderPath "C:\Temp" -OpenAfter
```

## Module Structure

```
PSSomeWebUIThings/
├── PSSomeWebUIThings.psd1   # Module manifest
├── PSSomeWebUIThings.psm1   # Module loader (dot-sources all .ps1 files)
├── README.md                # This file
├── LICENSE                  # PolyForm Noncommercial License
└── functions/               # Report, section, page and helper functions
```

## Author

**Loïc Ade**

## License

This project is licensed under the [PolyForm Noncommercial License 1.0.0](https://polyformproject.org/licenses/noncommercial/1.0.0/). See the [LICENSE](LICENSE) file for details.

In short:
- **Non-commercial use only** — You may use, modify, and distribute this software for any non-commercial purpose.
- **Attribution required** — You must include a copy of the license terms with any distribution.
- **No warranty** — The software is provided as-is.
