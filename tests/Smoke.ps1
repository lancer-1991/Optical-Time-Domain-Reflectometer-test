$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
[void][Reflection.Assembly]::LoadFrom((Join-Path $root 'bin\Release\OtdrSimulator.exe'))
$rows = [OtdrSimulator.BatchTableImporter]::Read((Join-Path $root 'examples\training.xlsx'))
if ($rows.Count -ne 2 -or $rows[0].Events -ne '0' -or $rows[1].SplicePositions -ne '1.5,3.5') {
    throw 'Unexpected training workbook import'
}
if ($rows[1].FiberStart -ne '1' -or $rows[1].FiberEnd -ne '2') { throw 'Fiber range changed' }
$alpha = [OtdrSimulator.SorWriter]::DefaultAttenuation(1550)
$end = [OtdrSimulator.SorWriter]::PowerDbmAt(0, $alpha, 5)
if ([Math]::Abs($end + 1.0) -gt 0.00001) { throw 'Unexpected simulated attenuation' }
Write-Output 'PASS: workbook, fiber range and simulated attenuation'
