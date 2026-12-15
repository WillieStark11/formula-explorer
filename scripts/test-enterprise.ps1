# Inspect the two MSI databases without running installation or custom actions.
[CmdletBinding()]
param(
    [string]$Directory = (Join-Path (Split-Path $PSScriptRoot -Parent) 'artifacts/enterprise')
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

function Read-MsiTable {
    param($Database, [string]$Table, [string[]]$Columns)

    $fields = ($Columns | ForEach-Object { '`' + $_ + '`' }) -join ', '
    $query = 'SELECT {0} FROM `{1}`' -f $fields, $Table
    $view = $Database.OpenView($query)
    try {
        [void]$view.Execute()
        while ($null -ne ($record = $view.Fetch())) {
            try {
                $row = @{}
                for ($i = 0; $i -lt $Columns.Count; $i++) {
                    $row[$Columns[$i]] = $record.StringData($i + 1)
                }
                [pscustomobject]$row
            }
            finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($record) }
        }
    }
    finally {
        [void]$view.Close()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($view)
    }
}

function Assert-MsiRegistryValue {
    param($Rows, [string]$Key, [string]$Name, [string]$Expected, [string]$Platform)

    $entries = @($Rows | Where-Object { $_.Key -eq $Key -and $_.Name -eq $Name })
    if ($entries.Count -ne 1 -or $entries[0].Value -cne $Expected) {
        throw "Unexpected or missing $Platform registry value HKLM\$Key [$Name]. Expected $Expected."
    }
}

function Test-EnterpriseDatabase {
    param($Database, [string]$Platform, [string]$ProductCode)

    $properties = @{}
    foreach ($row in Read-MsiTable $Database 'Property' @('Property', 'Value')) {
        $properties[$row.Property] = $row.Value
    }
    if ($properties['ALLUSERS'] -ne '1') { throw 'ALLUSERS must be 1.' }
    if ($properties['ProductCode'] -ne $ProductCode) { throw "Expected ProductCode $ProductCode." }
    $upgradeCode = '{A01AB49F-BDC8-4BAC-A901-01182329FA14}'
    if ($properties['ProductVersion'] -ne '1.1.0' -or $properties['UpgradeCode'] -ne $upgradeCode) {
        throw 'Unexpected release or upgrade family.'
    }
    $upgrades = @(Read-MsiTable $Database 'Upgrade' @('UpgradeCode', 'VersionMin', 'VersionMax', 'Attributes', 'ActionProperty'))
    $older = @($upgrades | Where-Object { $_.UpgradeCode -eq $upgradeCode -and !$_.VersionMin -and
        $_.VersionMax -eq '1.1.0' -and !([int]$_.Attributes -band 2) -and $_.ActionProperty -eq 'WIX_UPGRADE_DETECTED' })
    $newer = @($upgrades | Where-Object { $_.UpgradeCode -eq $upgradeCode -and $_.VersionMin -eq '1.1.0' -and
        !$_.VersionMax -and ([int]$_.Attributes -band 2) -and $_.ActionProperty -eq 'WIX_DOWNGRADE_DETECTED' })
    if ($older.Count -ne 1 -or $newer.Count -ne 1) { throw 'Missing 1.0 major upgrade or downgrade detection.' }
    $sequence = @{}
    foreach ($row in Read-MsiTable $Database 'InstallExecuteSequence' @('Action', 'Sequence')) {
        $sequence[$row.Action] = [int]$row.Sequence
    }
    if (!$sequence['FindRelatedProducts'] -or !$sequence['InstallInitialize'] -or
        $sequence['FindRelatedProducts'] -ge $sequence['InstallInitialize'] -or
        $sequence['RemoveExistingProducts'] -le $sequence['InstallInitialize'] -or
        $sequence['RemoveExistingProducts'] -ge $sequence['InstallFiles']) {
        throw 'Existing product must be removed within the installation transaction and before file replacement.'
    }

    $components = @{}
    foreach ($row in Read-MsiTable $Database 'Component' @('Component', 'Attributes', 'Directory_')) {
        # msidbComponentAttributes64bit selects the 64-bit registry view.
        $is64 = ([int]$row.Attributes -band 0x100) -ne 0
        if ($Platform -eq 'x86' -and $is64) { throw "64-bit component in x86 MSI: $($row.Component)." }
        $components[$row.Component] = $row
    }

    $files = @{}
    foreach ($row in Read-MsiTable $Database 'File' @('File', 'FileName', 'Component_', 'FileSize', 'Version')) {
        # FileName may have a short-name prefix such as FOO~1.DLL|.
        $name = ($row.FileName -split '\|')[-1]
        if ($name -in 'FormulaExplorer.Loader.dll', 'FormulaExplorer.dll', 'FormulaExplorer.Core.dll', 'FormulaExplorer-AddIn.xll', 'FormulaExplorer-AddIn64.xll') {
            if ($files.ContainsKey($name) -or [int]$row.FileSize -le 0 -or $row.Version -ne '1.1.0.0') { throw "Invalid file entry for $name." }
            $files[$name] = $row
        }
    }
    $loader = $files['FormulaExplorer.Loader.dll']
    if (!$loader -or $loader.File -cne 'LoaderFile') { throw 'Missing FormulaExplorer.Loader.dll with ID LoaderFile.' }
    $loaderDirectory = $components[$loader.Component_].Directory_
    $requiredXll = @('FormulaExplorer-AddIn.xll','FormulaExplorer.dll','FormulaExplorer.Core.dll')
    if ($Platform -eq 'x64') { $requiredXll += 'FormulaExplorer-AddIn64.xll' }
    foreach ($name in $requiredXll) {
        if (!$files.ContainsKey($name) -or $components[$files[$name].Component_].Directory_ -ne $loaderDirectory) {
            throw "$name must be installed beside FormulaExplorer.Loader.dll."
        }
    }

    $registry = @{ x86 = @(); x64 = @() }
    foreach ($row in Read-MsiTable $Database 'Registry' @('Root', 'Key', 'Name', 'Value', 'Component_')) {
        if ($row.Root -ne '2') { throw "Registry key outside HKLM: $($row.Key)." }
        $component = $components[$row.Component_]
        if (!$component) { throw "Unknown registry component $($row.Component_)." }
        $view = if ([int]$component.Attributes -band 0x100) { 'x64' } else { 'x86' }
        $registry[$view] += $row
    }

    $views = @('x86')
    if ($Platform -eq 'x64') { $views += 'x64' }
    $clsid = '{B41261BB-1BA2-483A-AAB9-A22013F52583}'
    $assembly = 'FormulaExplorer.Loader, Version=1.1.0.0, Culture=neutral, PublicKeyToken=null'
    $server = "Software\Classes\CLSID\$clsid\InprocServer32"
    # ProgID is shared by the two views. The CLSID and Excel keys are separate.
    Assert-MsiRegistryValue ($registry.x86 + $registry.x64) 'Software\Classes\FormulaExplorer.Loader\CLSID' '' $clsid 'shared'
    foreach ($view in $views) {
        $rows = $registry[$view]
        # MSI's # prefix encodes a DWORD rather than a string.
        Assert-MsiRegistryValue $rows 'Software\Microsoft\Office\Excel\Addins\FormulaExplorer.Loader' 'LoadBehavior' '#3' $view
        Assert-MsiRegistryValue $rows "Software\Classes\CLSID\$clsid\ProgId" '' 'FormulaExplorer.Loader' $view
        Assert-MsiRegistryValue $rows $server '' 'mscoree.dll' $view
        Assert-MsiRegistryValue $rows $server 'Class' 'FormulaExplorer.Loader.ExcelLoader' $view
        Assert-MsiRegistryValue $rows $server 'CodeBase' 'file:///[#LoaderFile]' $view
        Assert-MsiRegistryValue $rows $server 'Assembly' $assembly $view
        Assert-MsiRegistryValue $rows "$server\1.1.0.0" 'Assembly' $assembly $view
        Assert-MsiRegistryValue $rows "$server\1.1.0.0" 'CodeBase' 'file:///[#LoaderFile]' $view
    }
}

function Test-EnterprisePackage {
    param($Installer, [string]$FileName, [string]$Platform, [string]$ProductCode)

    $path = (Get-Item -LiteralPath (Join-Path $Directory $FileName)).FullName
    $database = $Installer.OpenDatabase($path, 0) # msiOpenDatabaseModeReadOnly
    try {
        $summary = $database.SummaryInformation(0)
        try {
            $template = $summary.Property(7) # PID_TEMPLATE
            $expected = if ($Platform -eq 'x64') { 'x64' } else { 'Intel' }
            if (($template -split ';')[0] -ne $expected) { throw "Unexpected MSI platform template '$template'." }
        }
        finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($summary) }
        Test-EnterpriseDatabase $database $Platform $ProductCode
        Write-Output "PASS $FileName ($Platform, $ProductCode)"
    }
    catch { throw "$FileName failed inspection. $($_.Exception.Message)" }
    finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($database) }
}

$installer = New-Object -ComObject WindowsInstaller.Installer
try {
    Test-EnterprisePackage $installer 'FormulaExplorer-1.1-Enterprise.msi' 'x64' '{3D3805F4-E07C-4EA2-A9C9-32A4C8E45A57}'
    Test-EnterprisePackage $installer 'FormulaExplorer-1.1-Enterprise-x86.msi' 'x86' '{9563FC68-1340-4FA1-9FCE-8EB84A840AFF}'
}
finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($installer) }
