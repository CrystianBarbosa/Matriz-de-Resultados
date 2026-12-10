param([Parameter(Mandatory)][string]$Matriz, [Parameter(Mandatory)][string]$Unidade, [int]$Ano, [string]$Sem,
      [Parameter(Mandatory)][int]$Coluna, [Parameter(Mandatory)][double]$Valor, [string]$Formato = '0.0%')
# Altera uma célula de uma linha existente da Tabela1 (aba Resumo), via Excel numa cópia local; só substitui o original se nada mudou nele.
$ErrorActionPreference = 'Stop'
$trab = Join-Path $env:TEMP ("matriz_" + [guid]::NewGuid().ToString('N') + '.xlsx')
Copy-Item $Matriz $trab -Force
$hashOrig = (Get-FileHash $Matriz).Hash
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$wb = $null; $ok = $false
try {
    $wb = $xl.Workbooks.Open($trab)
    for ($t = 0; $t -lt 20 -and $null -eq $wb; $t++) { Start-Sleep 2; try { $wb = $xl.Workbooks.Item(1) } catch {} }
    $lo = $wb.Worksheets.Item('Resumo').ListObjects.Item('Tabela1')
    $v = $lo.DataBodyRange.Value2; $achadas = @()
    for ($i = 1; $i -le $lo.ListRows.Count; $i++) {
        if (([string]$v[$i,2]).Trim() -eq $Unidade -and [string]$v[$i,3] -eq [string]$Ano -and [string]$v[$i,4] -eq $Sem) { $achadas += $i }
    }
    if ($achadas.Count -ne 1) { throw "esperava 1 linha de $Unidade $Ano $Sem, encontrei $($achadas.Count)" }
    $c = $lo.ListRows.Item($achadas[0]).Range.Cells.Item(1, $Coluna)
    Write-Output "  linha $($c.Row) col $Coluna : '$($c.Text)' -> $Valor"
    $c.Value2 = [double]$Valor; $c.NumberFormat = [string]::Copy($Formato)
    $xl.CalculateFull(); $wb.Save(); $ok = $true
} catch { Write-Output "ERRO: $($_.Exception.Message) (linha $($_.InvocationInfo.ScriptLineNumber))" }
finally {
    if ($wb) { try { $wb.Close($false) } catch {} }
    try { $xl.Quit() } catch {}
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
if ($ok) {
    if ((Get-FileHash $Matriz).Hash -ne $hashOrig) { Write-Output 'ERRO: a Matriz mudou durante a gravação. Nada foi substituído.'; $ok = $false }
    else { Copy-Item $trab $Matriz -Force }
}
Remove-Item $trab -ErrorAction SilentlyContinue
Write-Output "SALVO: $ok"
if (-not $ok) { exit 1 }
