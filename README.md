# Excel 常用脚本（PowerShell）

本文件夹包含多个常用 Excel 处理脚本，全部使用 PowerShell 编写。
注意：脚本使用 Excel COM，需要本机安装 Microsoft Excel。

## 脚本列表

### 1) 合并所有 Excel 的第 1 个 Sheet
脚本：`excel-merge-firstsheet.ps1`
说明：遍历当前目录及子目录，将每个 Excel 的第一个工作表内容按行顺序合并到 `結果.xlsx`。

运行：
```powershell
excel-merge-firstsheet.ps1
```

### 2) 统计指定列唯一值数量
脚本：`excel-unique-count.ps1`
说明：遍历所有工作表，统计指定列的唯一值数量，输出到 `結果.xlsx`。
参数修改：脚本内的 `$targetCol = 1`（1=A 列）。

运行：
```powershell
excel-unique-count.ps1
```

### 3) 按条件筛选行
脚本：`excel-filter-rows.ps1`
说明：按指定列匹配指定文本，复制符合条件的整行到 `結果.xlsx`。
参数修改：
- `$targetCol = 1`（1=A 列）
- `$matchText = '条件'`（匹配文本）

运行：
```powershell
excel-filter-rows.ps1
```

### 4) 按指定列去重
脚本：`excel-dedupe.ps1`
说明：按指定列去重，保留第一次出现的行，输出到 `結果.xlsx`。
参数修改：`$targetCol = 1`（1=A 列）。

运行：
```powershell
excel-dedupe.ps1
```

### 5) 按指定列拆分文件
脚本：`excel-split-by-column.ps1`
说明：按指定列的值拆分为多个 Excel 文件，输出到 `split_out` 文件夹。
参数修改：`$targetCol = 1`（1=A 列）。

运行：
```powershell
excel-split-by-column.ps1
```

### 6) 统计 Excel 文件及 Sheet 数量
脚本：`excel-sheet-report.ps1`
说明：统计当前目录（含子目录）的 Excel 文件数量，以及每个文件的 Sheet 数。
输出：`結果.xlsx`

运行：
```powershell
excel-sheet-report.ps1
```

### 7) 提取每个 Sheet 第 7 行起的 C~E 列
脚本：`excel-sheet-copy.ps1`
说明：遍历所有 Excel，抽取每个 Sheet 的第 7 行至末行 C~E 列，输出到 `結果.xlsx`。

运行：
```powershell
excel-sheet-copy.ps1
```

## 使用说明
- 在需要处理的目录中运行脚本（输出文件会生成在当前目录）。
- Excel 文件较多时运行时间会较长。
- 若输出文件已存在，会被覆盖。

