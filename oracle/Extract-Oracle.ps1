# Extract-Oracle.ps1
# Excel を「正解を出す機械」として使い、数式の評価結果を JSON に書き出す。
#
# 使い方:
#   powershell -NoProfile -ExecutionPolicy Bypass -File oracle/Extract-Oracle.ps1 `
#     -Cases oracle/cases.sample.json -Out oracle/results.sample.json
#
# 入力 (cases): [{ "cells": { "A1": 1, "A2": 2 }, "formula": "=A1+A2" }, ...]
# 出力 (results): [{ "formula": "...", "cells": {...}, "value": ... }, ...]
#
# 注意:
#   - Excel の Formula プロパティは英語の関数名・カンマ区切りで受け付ける。
#   - エラー値は Value2 が int32 の負数になるので Text から "#DIV/0!" 等を読む。

param(
  [string]$CasesPath = "oracle/cases.sample.json",
  [string]$OutPath = "oracle/results.sample.json"
)

$ErrorActionPreference = 'Stop'

$raw = Get-Content -Path $CasesPath -Raw -Encoding UTF8
$cases = ConvertFrom-Json -InputObject $raw
if ($cases -isnot [array]) { $cases = @($cases) }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false

$wb = $xl.Workbooks.Add()
$sheets = @()

try {
  foreach ($case in $cases) {
    # 既存の空シートを使い回す (先頭は既定のシート)
    if ($sheets.Count -eq 0) {
      $ws = $wb.Worksheets.Item(1)
    } else {
      $ws = $wb.Worksheets.Add()
    }

    if ($case.cells) {
      foreach ($p in $case.cells.PSObject.Properties) {
        $target = $ws.Range($p.Name)
        $val = $p.Value
        if ($val -is [bool]) {
          $target.Value2 = [bool]$val
        } elseif ($val -is [string]) {
          $target.NumberFormat = "@"
          $target.Value2 = [string]$val
        } elseif ($null -ne $val) {
          $target.Value2 = [double]$val
        }
      }
    }
    # 結果は Z1 に置く
    $ws.Range("Z1").Formula = [string]$case.formula
    $sheets += $ws
  }

  $xl.CalculateFull()

  Write-Output "DEBUG cases=$($cases.Count) sheets=$($sheets.Count)"

  $results = @()
  for ($i = 0; $i -lt $cases.Count; $i++) {
    $ws = $sheets[$i]
    $rng = $ws.Range("Z1")
    $v = $rng.Value2

    if ($null -eq $v) {
      $val = $null
    } elseif ($v -is [int] -and $v -lt -2000000000) {
      $val = $rng.Text   # エラー値 (#DIV/0! など)
    } else {
      $val = $v
    }

    $results += [ordered]@{
      formula = [string]$cases[$i].formula
      cells   = $cases[$i].cells
      value   = $val
    }
  }

  $json = $results | ConvertTo-Json -Depth 10
  Set-Content -Path $OutPath -Value $json -Encoding UTF8
  Write-Output "Wrote $($results.Count) results to $OutPath"
}
finally {
  $wb.Close($false)
  $xl.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
