@{
    # Module manifest for PSSomeWebUIThings

    # Script module associated with this manifest
    RootModule        = 'PSSomeWebUIThings.psm1'

    # Version number of this module
    ModuleVersion     = '1.0.0'

    # ID used to uniquely identify this module
    GUID              = '150a5030-47b3-4279-af27-b9e9df439261'

    # Author of this module
    Author            = 'Loïc Ade'

    # Description of the functionality provided by this module
    Description       = 'Standalone interactive HTML reports: tabbed UI shell, sidebar, sortable/filterable tables, detail, iframe and video sections.'

    # Minimum version of PowerShell required by this module
    PowerShellVersion = '5.1'

    # Functions to export from this module
    FunctionsToExport = '*'

    # Cmdlets to export from this module
    CmdletsToExport   = @()

    # Variables to export from this module
    VariablesToExport  = @()

    # Aliases to export from this module
    AliasesToExport    = @()

    # Private data to pass to the module specified in RootModule
    PrivateData       = @{
        PSData = @{
            Tags       = @('HTML', 'Report', 'WebUI', 'Export')
            LicenseUri = 'https://polyformproject.org/licenses/noncommercial/1.0.0/'
            ProjectUri = 'https://github.com/qqt-lo4/PSSomeWebUIThings'
        }
    }
}
