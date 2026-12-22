<#
====================================================================================
Dosya      : _Common\M365-ReportOutput.ps1
Amac       : Uyumluluk katmani (Faz 6.1, D-031). Kod src\M365Reports altindadir; bu dosya
             onu cagiran scriptin kapsamina yukler. Buraya fonksiyon eklemeyin.

KULLANIM (rapor scriptinin icinden):
    . (Join-Path $PSScriptRoot '_Common\M365-ReportOutput.ps1')

NOT: Bir scripti baska yere kopyalarken _Common ile birlikte src klasorunu de kopyalayin.
====================================================================================
#>

$script:M365ModuleRoot = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\M365Reports'
if (-not (Test-Path -LiteralPath (Join-Path $script:M365ModuleRoot 'Core\ReportOutput.ps1'))) {
    throw "Ortak rapor kodu bulunamadi: $script:M365ModuleRoot. Scripti kopyaladiysaniz 'src' klasorunu de kopyalayin."
}
# Dongu degiskeni cagiran scriptin kapsaminda kalir; adi bu yuzden ozel.
foreach ($m365SourceFile in @(Get-ChildItem -LiteralPath (Join-Path $script:M365ModuleRoot 'Core'), (Join-Path $script:M365ModuleRoot 'Collectors') -Filter '*.ps1' -Recurse -File)) {
    . $m365SourceFile.FullName
}
