$ErrorActionPreference = 'Stop'
$ids = if ([IO.Path]::GetExtension($env:GW_INPUT) -eq '.wps') { 'KWPS.Application','Word.Application' } else { 'Word.Application','KWPS.Application' }
foreach ($id in $ids) {
    $app = $null
    $doc = $null
    try {
        $app = New-Object -ComObject $id
        $app.Visible = $false
        $app.DisplayAlerts = 0
        $app.AutomationSecurity = 3
        $doc = $app.Documents.Open($env:GW_INPUT, $false, $true, $false)
        $doc.SaveAs([ref]$env:GW_OUTPUT, [ref]12)
        exit 0
    } catch {
        Write-Verbose $_
    } finally {
        if ($doc) { $doc.Close(0) }
        if ($app) { $app.Quit() }
    }
}
exit 1
