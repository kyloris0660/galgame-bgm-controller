# Windows PowerShell 5.1+. No administrator rights, downloads or process control.
[CmdletBinding()]
param(
    [string]$Desktop = [Environment]::GetFolderPath('DesktopDirectory'),
    [string]$Package = $PSScriptRoot
)
$ErrorActionPreference = 'Stop'
$source = Join-Path $Package 'GalBGMController'
$name = 'GalBGMController.exe'
$product = 'Galgame BGM Controller'
$exe = Get-Item -LiteralPath (Join-Path $source $name)
$version = $exe.VersionInfo.ProductVersion
if ($exe.VersionInfo.ProductName -ne $product -or $version -notmatch '^\d+\.\d+\.\d+$' -or
    !(Test-Path -LiteralPath (Join-Path $source '_internal\python313.dll'))) {
    throw 'Use the fully extracted Windows folder package.'
}

$shell = New-Object -ComObject WScript.Shell
$links = @(Get-ChildItem -LiteralPath $Desktop -Filter 'GalBGMController*.lnk' -File |
    Where-Object { [IO.Path]::GetFileName($shell.CreateShortcut($_.FullName).TargetPath) -eq $name })
if ($links.Count -ne 1) { throw 'Expected exactly one existing GalBGMController desktop shortcut.' }
$path = $links[0].FullName
$hash = (Get-FileHash -LiteralPath $path).Hash
$link = $shell.CreateShortcut($path)
$old = Get-Item -LiteralPath $link.TargetPath
if ($old.VersionInfo.ProductName -ne $product -or $link.Arguments -or
    $old.Directory.Name -ne 'GalBGMController' -or $old.Directory.Parent.Parent.Name -ne 'releases') {
    throw 'This helper only updates an existing folder release with no custom arguments.'
}
if ([version]$old.VersionInfo.ProductVersion -gt [version]$version) { throw 'Downgrade refused.' }
if ((Get-FileHash -LiteralPath $old.FullName).Hash -eq (Get-FileHash -LiteralPath $exe.FullName).Hash) {
    Write-Output "Already in use: $($old.FullName)"
    exit 0
}

$releases = $old.Directory.Parent.Parent.FullName
$token = Get-Date -Format 'yyyyMMdd-HHmmss-fff'
$dest = Join-Path $releases "$version-$token\GalBGMController"
$backup = Join-Path (Split-Path -Parent $releases) "backups\$token"
if ((Test-Path -LiteralPath $dest) -or (Test-Path -LiteralPath $backup)) { throw 'Destination already exists.' }
$files = @(Get-ChildItem -LiteralPath $source -Force -Recurse)
if ($files | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }) {
    throw 'Unexpected links in the extracted package.'
}
[void][IO.Directory]::CreateDirectory($backup)
$original = Join-Path $backup $links[0].Name
Copy-Item -LiteralPath $path -Destination $original
[void][IO.Directory]::CreateDirectory((Split-Path -Parent $dest))
Copy-Item -LiteralPath $source -Destination $dest -Recurse
foreach ($file in $files) {
    if (!$file.PSIsContainer) {
        $copy = Join-Path $dest $file.FullName.Substring($source.Length + 1)
        if ((Get-FileHash -LiteralPath $file.FullName).Hash -ne (Get-FileHash -LiteralPath $copy).Hash) {
            throw "File verification failed: $copy"
        }
    }
}

$target = Join-Path $dest $name
$staged = Join-Path $Desktop "GalBGM-$token.lnk"
if (Test-Path -LiteralPath $staged) { throw 'Staging name already in use.' }
Copy-Item -LiteralPath $original -Destination $staged
$next = $shell.CreateShortcut($staged)
$next.TargetPath = $target
$next.WorkingDirectory = $dest
$next.IconLocation = "$target,0"
$next.Description = "Galgame BGM Controller $version"
$next.Save()
function Test-GalBgmLink([string]$Location) {
    $saved = $shell.CreateShortcut($Location)
    return ($saved.TargetPath -eq $target -and $saved.WorkingDirectory -eq $dest -and
            ($saved.IconLocation -replace ',\s*0$', '') -eq $target -and !$saved.Arguments)
}
if (!(Test-GalBgmLink $staged) -or (Get-FileHash -LiteralPath $path).Hash -ne $hash) {
    throw 'Shortcut changed or verification failed. Original link left in place.'
}
[IO.File]::Replace($staged, $path, [System.Management.Automation.Language.NullString]::Value)
if (!(Test-GalBgmLink $path)) {
    Copy-Item -LiteralPath $original -Destination $path -Force
    throw 'Post-update validation failed. Restored the original shortcut.'
}
Write-Output "Ready: $target"
Write-Output "Shortcut backup: $original"
Write-Output 'Quit the old controller normally, then open the same desktop shortcut.'
