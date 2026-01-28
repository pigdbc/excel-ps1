# 按指定列去重并输出到結果.xlsx
$ErrorActionPreference = 'Stop' # 遇错停止

$root = Get-Location # 获取当前目录
$outFile = Join-Path $root '結果.xlsx' # 设置输出文件

$targetCol = 1 # 去重列索引（1=A）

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

$wsOut.Cells.Item(1,1).Value2 = 'ファイル名' # 写入表头
$wsOut.Cells.Item(1,2).Value2 = 'シート名' # 写入表头
$wsOut.Cells.Item(1,3).Value2 = '行データ' # 写入表头

$rowOut = 2 # 输出行号
foreach ($f in $files) { # 遍历文件
  $wb = $null # 初始化工作簿变量
  try { # 开始读取
    $wb = $excel.Workbooks.Open($f.FullName, $null, $true) # 以只读方式打开
    foreach ($ws in $wb.Worksheets) { # 遍历工作表
      $used = $ws.UsedRange # 获取使用区域
      $rows = $used.Rows.Count # 行数
      $cols = $used.Columns.Count # 列数
      $set = New-Object System.Collections.Generic.HashSet[string] # 初始化去重集合
      for ($r = 1; $r -le $rows; $r++) { # 遍历行
        $val = [string]$ws.Cells.Item($r, $targetCol).Text # 读取去重列文本
        if ($set.Add($val)) { # 第一次出现才写入
          $wsOut.Cells.Item($rowOut, 1).Value2 = $f.Name # 写入文件名
          $wsOut.Cells.Item($rowOut, 2).Value2 = $ws.Name # 写入sheet名
          for ($c = 1; $c -le $cols; $c++) { # 遍历列
            $wsOut.Cells.Item($rowOut, 2 + $c).Value2 = [string]$ws.Cells.Item($r, $c).Text # 写入行数据
          } # 结束列遍历
          $rowOut++ # 行号递增
        } # 结束去重判断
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
