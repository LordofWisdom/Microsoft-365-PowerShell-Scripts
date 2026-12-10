import re
LOAD = '''
# --- Ortak rapor cikti katmani (HTML + Excel, dogru kullanicinin Masaustu) ---
$script:CommonOutput = Join-Path $PSScriptRoot '_Common\\M365-ReportOutput.ps1'
if (-not (Test-Path -LiteralPath $script:CommonOutput)) {
    Write-Host "HATA: Ortak modul bulunamadi: $script:CommonOutput" -ForegroundColor Red
    exit 1
}
. $script:CommonOutput
'''
NEWPARAM = '''[Parameter(Mandatory=$false, HelpMessage="Raporların kaydedileceği klasör (boşsa ekranda sorulur; varsayılan Masaüstü)")]
    [string]$OutputDirectory,

    [Parameter(Mandatory=$false, HelpMessage="Soru sormadan Masaüstüne kaydet")]
    [switch]$NoPrompt,

    [Parameter(Mandatory=$false, HelpMessage="Script sonunda Graph/Exchange oturumunu kapat")]
    [switch]$Disconnect'''
COMMON_REMOVE = [
 r'    try \{\n        \$script:Results \| Export-Csv -Path \$ExportPath.*?\n    \}\n    catch \{\n.*?\n    \}\n',
 r'^[ \t]*\$(?:script:)?[Rr]esults \| Export-Csv -Path \$ExportPath[^\n]*\n',
 r'^[ \t]*Write-Host "(?:`n)?  Report(?: Location)?: \$ExportPath"[^\n]*\n',
]
OPEN = {
 'if':  r'    if \(Test-Path \$ExportPath\) \{.*?\n    \}\n(?=\}\nelse)',
 'oF':  r'    \$openFile = Read-Host "Would you like to open the CSV report\? \(Y/N\)"\n    if \(\$openFile -eq \'Y\' -or \$openFile -eq \'y\'\) \{\n        Invoke-Item \$ExportPath\n    \}',
 'o':   r'    \$open = Read-Host "Open CSV\? \(Y/N\)"\n    if \(\$open -eq \'Y\' -or \$open -eq \'y\'\) \{ Invoke-Item \$ExportPath \}',
}
def one(t, pat, repl, flags=0, must=True, label=''):
    new, n = re.subn(pat, lambda m: repl, t, count=1, flags=flags)
    if must: assert n == 1, 'NOT FOUND: ' + (label or pat[:60])
    return new
def patch(fname, strict, call, open_kind):
    t = open(fname, encoding='utf-8').read()
    t = one(t, r'(\[Parameter\([^\n]*\)\]\s*)?\[string\]\$ExportPath\s*=\s*"[^\n]*"', NEWPARAM, label='param')
    if strict: t = one(t, r'Set-StrictMode -Version Latest\n', 'Set-StrictMode -Version Latest\n' + LOAD, label='strict')
    else:      t = one(t, r'\n# Module validation', LOAD + '\n# Module validation', label='modval')
    for p in COMMON_REMOVE: t = one(t, p, '', re.S | re.M, must=False)
    t = one(t, OPEN[open_kind], call, re.S, label='open')
    assert '$ExportPath' not in t, fname + ' still references $ExportPath'
    open(fname, 'w', encoding='utf-8-sig').write(t)
    print('ok', fname)
