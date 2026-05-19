Describe 'ExchangeMailTrafficReport script quality gates' {
    BeforeAll {
        $script:RepositoryRoot = Split-Path -Parent $PSScriptRoot
        $script:ScriptPath = Join-Path $script:RepositoryRoot 'ExchangeMailTrafficReport-OpenSource.ps1'
        $script:ScriptText = Get-Content -LiteralPath $script:ScriptPath -Raw
    }

    It 'parses as valid PowerShell' {
        $tokens = $null
        $errors = $null

        [System.Management.Automation.Language.Parser]::ParseFile(
            $script:ScriptPath,
            [ref]$tokens,
            [ref]$errors
        ) | Out-Null

        $errors | Should BeNullOrEmpty
    }

    It 'contains a populated WPF XAML block' {
        $script:ScriptText | Should Match "(?s)\[xml\]\`$xaml = @'\s*<Window"
        $script:ScriptText | Should Match "(?s)</Window>\s*'@"
    }

    It 'declares the UI controls used by the event handlers' {
        $requiredControls = @(
            'RunButton',
            'ResultsGrid',
            'ExportButton',
            'BrowseButton',
            'StartPicker',
            'EndPicker',
            'CategoryBox',
            'StatusText'
        )

        foreach ($controlName in $requiredControls) {
            $script:ScriptText | Should Match "x:Name=`"$controlName`""
            $script:ScriptText | Should Match "FindName\('$controlName'\)"
        }
    }

    It 'does not silently trust PSGallery' {
        $script:ScriptText | Should Not Match 'Set-PSRepository\s+-Name\s+PSGallery\s+-InstallationPolicy\s+Trusted'
    }

    It 'prompts before dependency-changing actions' {
        $script:ScriptText | Should Match 'Confirm-WorkerDependencyChange'
        $script:ScriptText | Should Match 'Install-Module'
        $script:ScriptText | Should Match 'Install-PackageProvider'
    }
}
