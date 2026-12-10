<#
.SYNOPSIS
    Register (or remove) the md_Converter Windows Explorer context menu for the
    current user, using the paths of this checkout.

.DESCRIPTION
    The bundled .reg files contain absolute paths from the original author's
    machine. This script builds the same menu with the Python and
    md_Converter paths that actually exist on this machine.

    .md and .markdown get a single flat "Open Editor" command (no submenu).
    .docx gets a cascading "md_Converter" menu with two commands.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\install_context_menu.ps1
    powershell -ExecutionPolicy Bypass -File .\install_context_menu.ps1 -Uninstall
#>
param(
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"
$AppDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$Script = Join-Path $AppDir "md_Converter.py"
$Icon = Join-Path $AppDir "app_icon.ico"

$extensions = @(".md", ".markdown", ".docx")

function Remove-Menu {
    foreach ($ext in $extensions) {
        $shellKey = "HKCU:\Software\Classes\SystemFileAssociations\$ext\shell"
        if (-not (Test-Path $shellKey)) { continue }
        Get-ChildItem -Path $shellKey -ErrorAction SilentlyContinue |
            Where-Object { $_.PSChildName -like "md_Converter*" } |
            ForEach-Object {
                Remove-Item -Path $_.PSPath -Recurse -Force
                Write-Host "Removed $ext item $($_.PSChildName)"
            }
    }
}

if ($Uninstall) {
    Remove-Menu
    exit 0
}

$python = $null
$pw = Get-Command pythonw.exe -ErrorAction SilentlyContinue
if ($pw) {
    $python = $pw.Source
} else {
    $py = Get-Command python.exe -ErrorAction SilentlyContinue
    if ($py) {
        $sibling = Join-Path (Split-Path -Parent $py.Source) "pythonw.exe"
        $python = if (Test-Path $sibling) { $sibling } else { $py.Source }
    } else {
        $py = Get-Command py.exe -ErrorAction SilentlyContinue
        if ($py) {
            $sibling = Join-Path (Split-Path -Parent $py.Source) "pyw.exe"
            $python = if (Test-Path $sibling) { $sibling } else { $py.Source }
        }
    }
}
if (-not $python) {
    throw "Python was not found on PATH. Install Python or run this script from a virtualenv with Python on PATH."
}

Remove-Menu

function Get-CommandLine {
    param([string[]]$Arguments)
    $argString = ($Arguments | ForEach-Object { '"' + $_ + '"' }) -join " "
    ('"{0}" "{1}" {2} "%1"' -f $python, $Script, $argString).Trim()
}

function New-FlatCommand {
    param([string]$Extension, [string]$Name, [string]$Label, [string[]]$Arguments)

    $key = "HKCU:\Software\Classes\SystemFileAssociations\$Extension\shell\$Name"
    New-Item -Path "$key\command" -Force | Out-Null
    Set-ItemProperty -Path $key -Name "MUIVerb" -Value $Label
    if (Test-Path $Icon) { Set-ItemProperty -Path $key -Name "Icon" -Value $Icon }
    Set-ItemProperty -Path "$key\command" -Name "(default)" -Value (Get-CommandLine -Arguments $Arguments)
}

foreach ($ext in @(".md", ".markdown")) {
    New-FlatCommand -Extension $ext -Name "md_Converter_01_OpenEditor" -Label "Open Editor" -Arguments @("--edit")
    Write-Host "Registered Open Editor for $ext"
}

# .docx keeps a cascading submenu.
$root = "HKCU:\Software\Classes\SystemFileAssociations\.docx\shell\md_Converter"
New-Item -Path "$root\shell\01_ConvertToMarkdown\command" -Force | Out-Null
Set-ItemProperty -Path $root -Name "MUIVerb" -Value "md_Converter"
if (Test-Path $Icon) { Set-ItemProperty -Path $root -Name "Icon" -Value $Icon }
Set-ItemProperty -Path $root -Name "SubCommands" -Value ""
Set-ItemProperty -Path "$root\shell\01_ConvertToMarkdown" -Name "MUIVerb" -Value "Convert to Markdown"
Set-ItemProperty -Path "$root\shell\01_ConvertToMarkdown\command" -Name "(default)" -Value (Get-CommandLine -Arguments @())

New-Item -Path "$root\shell\02_ConvertAndOpen\command" -Force | Out-Null
Set-ItemProperty -Path "$root\shell\02_ConvertAndOpen" -Name "MUIVerb" -Value "Convert to Markdown && Open in Editor"
Set-ItemProperty -Path "$root\shell\02_ConvertAndOpen\command" -Name "(default)" -Value (Get-CommandLine -Arguments @("--edit"))
Write-Host "Registered .docx menu"

Write-Host "Done. Python: $python"
