# Regeln für PSScriptAnalyzer (geprüft in .github/workflows/pr-checks.yml).
# Lokal: Invoke-ScriptAnalyzer -Path deploy/windows -Settings deploy/windows/PSScriptAnalyzerSettings.psd1
@{
    Severity     = @('Error', 'Warning', 'Information')
    ExcludeRules = @(
        # Das Skript ist für die interaktive Installation gedacht; farbige
        # Konsolenausgabe ist gewollt.
        'PSAvoidUsingWriteHost'
    )
    Rules        = @{
        PSUseCompatibleSyntax = @{
            Enable         = $true
            TargetVersions = @('5.1', '7.4')
        }
    }
}
