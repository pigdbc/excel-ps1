# 扫描当前目录（含子目录）的 Excel 文件，输出結果.xlsx
$ErrorActionPreference = 'Stop' # 遇到错误立即停止

$root = Get-Location # 获取当前目录
$outFile = Join-Path $root '結果.xlsx' # 设置输出文件路径

$excelExt = @('*.xlsx','*.xls','*.xlsm','*.xlsb') # 支持的扩展名
$files = @() # 初始化文件列表
foreach ($ext in $excelExt) { # 遍历扩展名
  $files += Get-ChildItem -Path $root -Recurse -File -Filter $ext -ErrorAction SilentlyContinue # 收集文件
} # 结束遍历扩展名

$excel = New-Object -ComObject Excel.Application # 启动 Excel COM
$excel.Visible = $false # 不显示界面
$excel.DisplayAlerts = $false # 关闭提示

$wbOut = $excel.Workbooks.Add() # 新建输出工作簿
$ws = $wbOut.Worksheets.Item(1) # 选择第一个工作表
$ws.Cells.Item(1,1).Value2 = 'ファイルパス' # 写入表头
$ws.Cells.Item(1,2).Value2 = 'シート数' # 写入表头

$row = 2 # 输出行号
foreach ($f in $files) { # 遍历文件
  try { # 开始读取
    $wb = $excel.Workbooks.Open($f.FullName, $null, $true) # 以只读方式打开
    $count = $wb.Worksheets.Count # 读取 sheet 数量
    $wb.Close($false) # 关闭工作簿
  } catch { # 捕获异常
    $count = '読み取り失敗' # 标记失败
    try { if ($wb) { $wb.Close($false) } } catch {} # 尝试关闭
  } # 结束异常处理
  $ws.Cells.Item($row,1).Value2 = $f.FullName # 写入路径
  $ws.Cells.Item($row,2).Value2 = $count # 写入数量
  $row++ # 行号递增
} # 结束遍历文件

$ws.Cells.Item(1,4).Value2 = 'Excelファイル総数' # 写入总数标题
$ws.Cells.Item(1,5).Value2 = $files.Count # 写入总数值

$wbOut.SaveAs($outFile) # 保存输出
$wbOut.Close($true) # 关闭输出簿
$excel.Quit() # 退出 Excel

[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) | Out-Null # 释放 COM
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($wbOut) | Out-Null # 释放 COM
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null # 释放 COM

Write-Host "生成完了: $outFile" # 输出提示
