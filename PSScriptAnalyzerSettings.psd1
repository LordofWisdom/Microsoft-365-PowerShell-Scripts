@{
    # Proje PSScriptAnalyzer ayarlari. Kullanim:
    #   Invoke-ScriptAnalyzer -Path . -Recurse -Settings .\PSScriptAnalyzerSettings.psd1
    #
    # CI kapisi: yalnizca Error duzeyi basarisiz sayilir (tests\Static\Static.Tests.ps1).
    # Warning'ler raporlanir ama kapi degildir; mevcut uyarilar Faz 3'te azaltilacak
    # (or. 30 bos catch - IP-02, kullanilmayan parametreler - IP-09).
    Severity     = @('Error', 'Warning')

    ExcludeRules = @(
        # Scriptler etkilesimli konsol araclaridir; renkli ilerleme ciktisi bilincli bir tasarimdir.
        'PSAvoidUsingWriteHost'
        # Bicimsel; davranis etkisi yok. Ayri bir temizlik commit'inde ele alinabilir.
        'PSAvoidTrailingWhitespace'
    )
}
