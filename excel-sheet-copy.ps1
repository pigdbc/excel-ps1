# 当前目录（含子目录）提取各sheet第7行至末行C~E列，输出結果.xlsx
$ErrorActionPreference = 'Stop' # 遇错停止

$root = Get-Location # 获取当前目录
$outFile = Join-Path $root '結果.xlsx' # 设置输出文件

$excelExt = @('*.xlsx','*.xls','*.xlsm','*.xlsb') # 支持的扩展名
$files = @() # 初始化文件列表
foreach ($ext in $excelExt) { # 遍历扩展名
  $files += Get-ChildItem -Path $root -Recurse -File -Filter $ext -ErrorAction SilentlyContinue # 收集文件
} # 结束遍历扩展名

$excel = New-Object -ComObject Excel.Application # 启动 Excel COM
$excel.Visible = $false # 不显示界面
$excel.DisplayAlerts = $false # 关闭提示

$wbOut = $excel.Workbooks.Add() # 新建输出工作簿
$wsOut = $wbOut.Worksheets.Item(1) # 选择第一个工作表

$wsOut.Range('A:E').NumberFormat = '@' # 设为文本格式

$wsOut.Cells.Item(1,1).Value2 = 'ファイル名' # 写入表头
$wsOut.Cells.Item(1,2).Value2 = 'シート名' # 写入表头
$wsOut.Cells.Item(1,3).Value2 = 'C列' # 写入表头
$wsOut.Cells.Item(1,4).Value2 = 'D列' # 写入表头
$wsOut.Cells.Item(1,5).Value2 = 'E列' # 写入表头

$rowOut = 2 # 输出行号
foreach ($f in $files) { # 遍历文件
  $wb = $null # 初始化工作簿变量
  try { # 开始读取
    $wb = $excel.Workbooks.Open($f.FullName, $null, $true) # 以只读方式打开
    foreach ($ws in $wb.Worksheets) { # 遍历工作表
      $used = $ws.UsedRange # 获取使用区域
      $lastRow = $used.Rows.Count + $used.Row - 1 # 计算最后行
      if ($lastRow -lt 7) { continue } # 跳过不足行

      for ($r = 7; $r -le $lastRow; $r++) { # 从第7行遍历
        $c = $ws.Cells.Item($r, 3) # 读取C列
        $d = $ws.Cells.Item($r, 4) # 读取D列
        $e = $ws.Cells.Item($r, 5) # 读取E列

        $wsOut.Cells.Item($rowOut, 1).Value2 = $f.Name # 写入文件名
        $wsOut.Cells.Item($rowOut, 2).Value2 = $ws.Name # 写入sheet名
        $wsOut.Cells.Item($rowOut, 3).Value2 = [string]$c.Text # 写入C列文本
        $wsOut.Cells.Item($rowOut, 4).Value2 = [string]$d.Text # 写入D列文本
        $wsOut.Cells.Item($rowOut, 5).Value2 = [string]$e.Text # 写入E列文本
        $rowOut++ # 行号递增
      } # 结束行遍历
    } # 结束sheet遍历
  } catch { # 捕获异常
    # 读取失败直接跳过
  } finally { # 收尾处理
    try { if ($wb) { $wb.Close($false) } } catch {} # 关闭工作簿
  } # 结束异常处理
} # 结束文件遍历

$wbOut.SaveAs($outFile) # 保存输出
$wbOut.Close($true) # 关闭输出
$excel.Quit() # 退出 Excel

[System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsOut) | Out-Null # 释放 COM
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($wbOut) | Out-Null # 释放 COM
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null # 释放 COM

Write-Host "生成完了: $outFile" # 输出提示
