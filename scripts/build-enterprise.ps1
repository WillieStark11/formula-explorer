param(
    [string]$WixPath = 'wix',
    [string]$PayloadArchive,
    [switch]$NoRestore,
    [switch]$SkipIce
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$out = Join-Path $root 'artifacts'
$env:DOTNET_CLI_HOME = Join-Path $root '.dotnet'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:MSBuildEnableWorkloadResolver = 'false'
if (-not $PayloadArchive) { $PayloadArchive = Join-Path $out 'payload.zip' }
$archive = (Resolve-Path -LiteralPath $PayloadArchive).Path
$wix = (Get-Command $WixPath -CommandType Application).Source
$source = Join-Path $root 'src/FormulaExplorer.Enterprise'
$loader = Join-Path $root 'src/FormulaExplorer.Loader'
$restore = @()
if ($NoRestore) { $restore += '--no-restore' }
dotnet build $loader -c Release -v minimal @restore
if ($LASTEXITCODE) { throw 'Loader build failed' }
$dll = Join-Path $loader 'bin/Release/net48/FormulaExplorer.Loader.dll'
$loaderVersion = [Reflection.AssemblyName]::GetAssemblyName($dll).Version
if ($loaderVersion -ne [version]'1.1.0.0') { throw 'Review the MSI version and ProductCodes before shipping a new release.' }
$version = $loaderVersion.ToString(2)

# Generate components only from this release. Never harvest an old installation tree.
$stage = Join-Path $out ('enterprise/' + [guid]::NewGuid().ToString('N'))
$payload = Join-Path $stage 'payload'
Expand-Archive -LiteralPath $archive -DestinationPath $payload
$directories = @{ '' = 'ExplorerDirectory'; 'docs' = 'Documentation'; 'licenses' = 'Licenses'
    'runtimes\win-x64\native' = 'Native64'; 'runtimes\win-x86\native' = 'Native32' }
foreach ($required in 'FormulaExplorer-AddIn.xll','FormulaExplorer-AddIn64.xll','FormulaExplorer.dll','FormulaExplorer.Core.dll',
        'FormulaExplorer-AddIn.dna','FormulaExplorer-AddIn64.dna','PACKAGE-SHA256.txt','ClosedXML.Parser.dll','Microsoft.Data.Sqlite.dll',
        'runtimes/win-x86/native/e_sqlite3.dll','runtimes/win-x64/native/e_sqlite3.dll') {
    if (-not (Test-Path -LiteralPath (Join-Path $payload $required) -PathType Leaf)) { throw "Missing $required" }
    if ($required -like 'FormulaExplorer*.dll' -or $required -like '*.xll') {
        if ([Diagnostics.FileVersionInfo]::GetVersionInfo((Join-Path $payload $required)).ProductVersion -ne $version) {
            throw "$required does not match release $version."
        }
    }
}
$manifest = @{}
foreach ($line in (Get-Content -LiteralPath (Join-Path $payload 'PACKAGE-SHA256.txt'))) {
    if ($line -notmatch '^([a-fA-F0-9]{64})  (.+)$') { throw 'Bad payload manifest' }
    $manifest[$Matches[2].Replace('/','\')] = $Matches[1]
}
$files = @('<Include xmlns="http://wixtoolset.org/schemas/v4/wxs">')
foreach ($file in (Get-ChildItem -LiteralPath $payload -Recurse -File | Sort-Object FullName)) {
    $relative = $file.FullName.Substring($payload.Length + 1)
    if ($relative -ne 'PACKAGE-SHA256.txt') {
        if ($manifest[$relative] -ne (Get-FileHash -LiteralPath $file.FullName).Hash) { throw "Bad checksum for $relative" }
        $manifest.Remove($relative)
    }
    $directory = $directories[[IO.Path]::GetDirectoryName($relative)]
    if (-not $directory) { throw "Unexpected directory for $relative" }
    $files += '<Component Directory="{0}" Guid="*"><File Source="$(var.Payload)\{1}" KeyPath="yes" /></Component>' -f $directory, [Security.SecurityElement]::Escape($relative)
}
if ($manifest.Count) { throw 'Missing files listed in payload manifest' }
$files + '</Include>' | Set-Content -LiteralPath (Join-Path $stage 'Files.wxi') -Encoding UTF8
foreach ($arch in 'x64','x86') {
    $suffix = if ($arch -eq 'x86') { '-x86' } else { '' }
    $msi = Join-Path $out "enterprise/FormulaExplorer-$version-Enterprise$suffix.msi"
    $flags = @()
    if ($SkipIce) { $flags += '-sval' }
    & $wix build (Join-Path $source 'Enterprise.wxs') -arch $arch -I $stage -I $source -d "Payload=$payload" -d "LoaderPath=$dll" -d "LoaderVersion=$loaderVersion" -intermediateFolder (Join-Path $stage $arch) -o $msi @flags
    if ($LASTEXITCODE) { throw "MSI build failed ($arch)" }
    Get-FileHash -LiteralPath $msi
}
