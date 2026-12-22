# M365Reports modulu (Faz 6, D-031). Disa acilan fonksiyonlar M365Reports.psd1 icinde sabittir.
# Modul cagiranin tercih degiskenlerini almaz; bu yuzden burada acikca ayarlanir.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

foreach ($m365SourceFile in @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'Core'), (Join-Path $PSScriptRoot 'Collectors') -Filter '*.ps1' -Recurse -File)) {
    . $m365SourceFile.FullName
}
