# Checks that a tag matches the project version, then writes that version's
# CHANGELOG.md section to a file for use as the GitHub release notes.
param(
    [Parameter(Mandatory)] [string] $Tag,
    [Parameter(Mandatory)] [string] $OutFile
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$version = $Tag -replace '^v', ''

$projectVersion = ([xml](Get-Content "$root/PSTExporterApp.csproj" -Raw)).Project.PropertyGroup.Version
if ($projectVersion -ne $version) {
    throw "Tag $Tag does not match <Version>$projectVersion</Version> in PSTExporterApp.csproj."
}

$changelog = Get-Content "$root/CHANGELOG.md" -Raw
$pattern = '(?ms)^## \[' + [regex]::Escape($version) + '\][^\n]*\n(.*?)(?=^## \[|^\[[^\]]+\]: |\z)'
$match = [regex]::Match($changelog, $pattern)
if (-not $match.Success -or -not $match.Groups[1].Value.Trim()) {
    throw "CHANGELOG.md has no notes for version $version."
}

Set-Content -Path $OutFile -Value $match.Groups[1].Value.Trim()
