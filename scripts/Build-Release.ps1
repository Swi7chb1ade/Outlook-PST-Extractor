# Builds both release zips:
#   standalone      .NET is built in, so nothing else needs installing
#   needs-dotnet10  much smaller, but uses the installed .NET 10 Desktop Runtime
param(
    [Parameter(Mandatory)] [string] $Version,
    [string] $OutDir = 'publish'
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$projects = 'src/Gui/OutlookPstExtractor.csproj', 'src/Cli/PSTExporterApp.csproj'
$editions = [ordered]@{
    'standalone'     = @('--self-contained', 'true', '-p:EnableCompressionInSingleFile=true', '-p:IncludeNativeLibrariesForSelfExtract=true')
    'needs-dotnet10' = @('--self-contained', 'false')
}

foreach ($edition in $editions.Keys) {
    $folder = Join-Path $OutDir $edition
    foreach ($project in $projects) {
        dotnet publish "$root/$project" -c Release -r win-x64 -p:PublishSingleFile=true -p:DebugType=none -o $folder $editions[$edition]
        if ($LASTEXITCODE) { throw "Publishing $project ($edition) failed." }
    }

    Copy-Item "$root/README.md", "$root/LICENSE" $folder
    Compress-Archive "$folder/*" (Join-Path $OutDir "PSTExporterApp-$Version-$edition.zip") -Force
}
