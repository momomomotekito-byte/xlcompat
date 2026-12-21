# Make-Sample.ps1
# xlsx リーダーの検証用サンプルを作る。
param([string]$OutPath = "oracle/sample.xlsx")

$ErrorActionPreference = 'Stop'
$full = Join-Path (Get-Location).Path $OutPath

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Add()
try {
  $ws = $wb.Worksheets.Item(1)
  $ws.Range("A1").Value2 = 10
  $ws.Range("A2").Value2 = 20
  $ws.Range("A3").Formula = "=SUM(A1:A2)"
  $ws.Range("B1").Value2 = "hello"
  $ws.Range("B2").Formula = "=A3*2"
  $ws.Range("C1").Formula = '=IF(A1>5,"big","small")'
  $ws.Range("C2").Formula = "=VLOOKUP(20,A1:B2,2,FALSE)"

  # 2枚目のシートとシート間参照
  $ws2 = $wb.Worksheets.Add()
  $ws2.Name = "Data"
  $ws2.Range("A1").Value2 = 123
  $ws2.Range("A2").Value2 = 77
  $ws.Range("D1").Formula = "=Data!A1*2"
  $ws.Range("D2").Formula = "=SUM(Data!A1:A2)"
  $ws.Range("D3").Formula = "=Data!A1+Sheet1!A1"

  # 名前付き範囲
  $wb.Names.Add("MyRange", "=Sheet1!`$A`$1:`$A`$2") | Out-Null
  $ws.Range("E1").Formula = "=SUM(MyRange)"

  $wb.SaveAs($full, 51)  # 51 = xlOpenXMLWorkbook
  Write-Output "Saved $full"
}
finally {
  $wb.Close($false)
  $xl.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
