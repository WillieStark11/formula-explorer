param([string]$WixPath = 'wix', [switch]$SkipTests, [switch]$NoRestore)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$wix=(Get-Command $WixPath -CommandType Application).Source
$env:DOTNET_CLI_HOME=Join-Path $root '.dotnet'
$env:DOTNET_CLI_TELEMETRY_OPTOUT='1'
$env:DOTNET_SKIP_FIRST_TIME_EXPERIENCE='1'
$env:MSBuildEnableWorkloadResolver='false'
$restoreArguments=@()
if($NoRestore){$restoreArguments=@('--no-restore')}
Push-Location $root
try {
    dotnet build src/FormulaExplorer.AddIn/FormulaExplorer.AddIn.csproj -c Release -o artifacts/build -v minimal @restoreArguments
    if($LASTEXITCODE -ne 0){throw 'Add-in build failed'}
    if(-not $SkipTests) {
        dotnet build tests/FormulaExplorer.Tests/FormulaExplorer.Tests.csproj -c Release -v minimal @restoreArguments
        if($LASTEXITCODE -ne 0){throw 'Test build failed'}
        & './tests/FormulaExplorer.Tests/bin/Release/net48/FormulaExplorer.Tests.exe'
        if($LASTEXITCODE -ne 0){throw 'Tests failed'}
    }
    $output=Join-Path $root 'artifacts'
    New-Item -ItemType Directory -Path $output -Force | Out-Null
    $publish=Join-Path $root 'artifacts/build'
    $stage=Join-Path $output 'package'
    if(Test-Path -LiteralPath $stage) {
        $resolved=(Resolve-Path -LiteralPath $stage).Path
        if(-not $resolved.StartsWith($output+[IO.Path]::DirectorySeparatorChar,[StringComparison]::OrdinalIgnoreCase)){throw 'Unsafe staging path'}
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    # Older build directories can still contain the Office PIA from 0.5.7.
    Get-ChildItem -LiteralPath $publish -File | Where-Object {
        $_.Extension -in '.dll','.xll','.dna','.config' -and $_.Name -ne 'Microsoft.Office.Interop.Excel.dll'
    } | Copy-Item -Destination $stage
    # The release ships loose XLL loaders. Apply the same version resource that
    # Excel-DNA automatically copies when it packages a single-file add-in.
    $assets=Get-Content -LiteralPath (Join-Path $root 'src/FormulaExplorer.AddIn/obj/project.assets.json') -Raw | ConvertFrom-Json
    $dnaPackage=$assets.libraries.PSObject.Properties | Where-Object Name -Like 'ExcelDna.AddIn/*'
    $taskRuntime=if ($PSVersionTable.PSEdition -eq 'Core') { 'net6.0-windows7.0' } else { 'net462' }
    $taskPath=Join-Path $root ('.packages/'+$dnaPackage.Value.path+'/tools/'+$taskRuntime+'/ExcelDna.AddIn.Tasks.dll')
    $resourceUpdater=[Reflection.Assembly]::LoadFrom($taskPath).GetType('ResourceHelper+ResourceUpdater',$true)
    $addInDll=Join-Path $stage 'FormulaExplorer.dll'
    $productVersion=[Diagnostics.FileVersionInfo]::GetVersionInfo($addInDll).ProductVersion
    foreach ($xll in Get-ChildItem -LiteralPath $stage -Filter '*.xll') {
        $writer=[Activator]::CreateInstance($resourceUpdater,@($xll.FullName,$false,$null))
        try { $writer.CopyFileVersion($addInDll) } catch { $writer.EndUpdate($true); throw }
        $writer.EndUpdate()
        if ([Diagnostics.FileVersionInfo]::GetVersionInfo($xll.FullName).ProductVersion -ne $productVersion) {
            throw "Incorrect version resource in $($xll.Name)"
        }
    }
    foreach($arch in 'x86','x64') {
        $native=Join-Path $root ('.packages/SQLitePCLRaw.lib.e_sqlite3/2.1.6/runtimes/win-'+$arch+'/native/e_sqlite3.dll')
        $destination=Join-Path $stage ('runtimes/win-'+$arch+'/native')
        New-Item -ItemType Directory -Path $destination -Force | Out-Null
        Copy-Item -LiteralPath $native -Destination $destination
    }
    Copy-Item -LiteralPath (Join-Path $root 'README.md') -Destination $stage
    Copy-Item -LiteralPath (Join-Path $root 'LICENSE') -Destination $stage
    Copy-Item -LiteralPath (Join-Path $root 'THIRD-PARTY-NOTICES.md') -Destination $stage
    Copy-Item -LiteralPath (Join-Path $root 'licenses') -Destination $stage -Recurse
    $docStage=Join-Path $stage 'docs'
    New-Item -ItemType Directory -Path $docStage -Force | Out-Null
    foreach($name in 'SECURITY.md','VALIDATION.md','ARIXCEL-COMPARISON.md','REQUIREMENTS.md','FormulaExplorer-SCCM.txt') {
        Copy-Item -LiteralPath (Join-Path $root ('docs/'+$name)) -Destination $docStage
    }
    $components=@($assets.libraries.PSObject.Properties | Where-Object {$_.Value.type -eq 'package'} | ForEach-Object {
        $parts=$_.Name.Split('/'); [ordered]@{name=$parts[0];version=$parts[1];nugetContentHash=$_.Value.sha512}
    })
    [ordered]@{description='Resolved NuGet dependencies, including build-only packages. Actual distributed files are listed in PACKAGE-SHA256.txt.';components=$components} | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $stage 'DEPENDENCIES.json') -Encoding UTF8
    Get-ChildItem -LiteralPath $stage -File -Recurse | Sort-Object FullName | ForEach-Object {
        (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash+'  '+$_.FullName.Substring($stage.Length+1).Replace('\','/')
    } | Set-Content -LiteralPath (Join-Path $stage 'PACKAGE-SHA256.txt') -Encoding UTF8
    Compress-Archive -Path (Join-Path $stage '*') -DestinationPath (Join-Path $output 'payload.zip') -Force
    & (Join-Path $PSScriptRoot 'build-enterprise.ps1') -WixPath $wix -NoRestore:$NoRestore
    & (Join-Path $PSScriptRoot 'test-enterprise.ps1')
    dotnet build src/FormulaExplorer.Uninstall/FormulaExplorer.Uninstall.csproj -c Release -v minimal @restoreArguments
    if($LASTEXITCODE -ne 0){throw 'Uninstaller build failed'}
    Copy-Item -LiteralPath 'src/FormulaExplorer.Uninstall/bin/Release/net48/FormulaExplorer.Uninstall.exe' -Destination $output -Force
    dotnet build src/FormulaExplorer.Setup/FormulaExplorer.Setup.csproj -c Release -v minimal @restoreArguments
    if($LASTEXITCODE -ne 0){throw 'Installer build failed'}
    $setup=Join-Path $output "FormulaExplorer-$productVersion-Setup.exe"
    $removal=Join-Path $output "FormulaExplorer-$productVersion-Uninstall.exe"
    Copy-Item -LiteralPath 'src/FormulaExplorer.Setup/bin/Release/net48/FormulaExplorer.Setup.exe' -Destination $setup -Force
    Copy-Item -LiteralPath (Join-Path $output 'FormulaExplorer.Uninstall.exe') -Destination $removal -Force
    foreach($exe in $setup,$removal) {
        if ([Diagnostics.FileVersionInfo]::GetVersionInfo($exe).ProductVersion -ne $productVersion) {
            throw "Release version mismatch: $exe"
        }
    }
    $bundle=[Reflection.Assembly]::Load([IO.File]::ReadAllBytes($setup))
    $packages=@("enterprise/FormulaExplorer-$productVersion-Enterprise.msi","enterprise/FormulaExplorer-$productVersion-Enterprise-x86.msi")
    foreach($name in @('FormulaExplorer.Uninstall.exe','payload.zip') + $packages) {
        $stream=$bundle.GetManifestResourceStream([IO.Path]::GetFileName($name))
        if(!$stream){throw "Missing embedded component: $name"}
        try {
            if((Get-FileHash -InputStream $stream).Hash -ne (Get-FileHash -LiteralPath (Join-Path $output $name)).Hash){throw "Mismatch: $name"}
        } finally { $stream.Dispose() }
    }
    $files=@($setup,$removal,(Join-Path $output $packages[0]),(Join-Path $output $packages[1]))
    Get-FileHash -LiteralPath $files | ForEach-Object { $_.Hash+'  '+[IO.Path]::GetFileName($_.Path) } | Set-Content -LiteralPath (Join-Path $output 'SHA256SUMS.txt') -Encoding ASCII
    Get-Content -LiteralPath (Join-Path $output 'SHA256SUMS.txt')
} finally { Pop-Location }
