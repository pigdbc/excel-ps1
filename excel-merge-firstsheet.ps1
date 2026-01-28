# 合并当前目录（含子目录）所有 Excel 的第1个sheet到結果.xlsx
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
$wsOut.Range('A:Z').NumberFormat = '@' # 设为文本格式

$rowOut = 1 # 输出行号
foreach ($f in $files) { # 遍历文件
  $wb = $null # 初始化工作簿变量
  try { # 开始读取
    $wb = $excel.Workbooks.Open($f.FullName, $null, $true) # 以只读方式打开
    $ws = $wb.Worksheets.Item(1) # 取第一个sheet
    $used = $ws.UsedRange # 获取使用区域
    $rows = $used.Rows.Count # 行数
    $cols = $used.Columns.Count # 列数
    for ($r = 1; $r -le $rows; $r++) { # 遍历行
      for ($c = 1; $c -le $cols; $c++) { # 遍历列
        $wsOut.Cells.Item($rowOut, $c).Value2 = [string]$ws.Cells.Item($r, $c).Text # 以文本写入
      } # 结束列遍历
      $rowOut++ # 行号递增
    } # 结束行遍历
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
