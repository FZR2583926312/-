$docPath = 'C:\Users\jg\Desktop\地质评估报告\工程案例\河北省阜平县石漕沟水库枢纽工程地质灾害危险性评估报告.backup.doc'
$outJson = 'C:\Users\jg\Desktop\地质评估报告\工程案例\石漕沟案例表格提取结果.json'
$outMd = 'C:\Users\jg\Desktop\地质评估报告\工程案例\石漕沟案例表格提取结果.md'

function Clean-Text([string]$text) {
    if ($null -eq $text) { return '' }
    $t = $text -replace "[`r`a`f`v]", ''
    $t = $t -replace [char]7, ''
    $t = $t -replace '\s+', ' '
    return $t.Trim()
}

$word = $null
$doc = $null

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($docPath, $false, $true)

    $paragraphCache = @()
    foreach ($paragraph in $doc.Paragraphs) {
        $range = $paragraph.Range
        $text = Clean-Text $range.Text
        if ([string]::IsNullOrWhiteSpace($text)) { continue }
        $paragraphCache += [pscustomobject]@{
            Start = [int]$range.Start
            End = [int]$range.End
            Text = $text
        }
    }

    $tables = @()
    for ($i = 1; $i -le $doc.Tables.Count; $i++) {
        $table = $doc.Tables.Item($i)
        $range = $table.Range
        $startPos = [int]$range.Start
        $endPos = [int]$range.End

        $currentChapter = ''
        $currentSection = ''
        $currentSubsection = ''
        $tableTitle = ''
        $prevParagraph = ''
        $nextParagraph = ''

        foreach ($p in $paragraphCache) {
            if ($p.Start -ge $startPos) {
                $nextParagraph = $p.Text
                break
            }
            if ($p.Text -match '^第[一二三四五六七八九十]+章') { $currentChapter = $p.Text }
            elseif ($p.Text -match '^[一二三四五六七八九十]+、') { $currentSection = $p.Text }
            elseif ($p.Text -match '^（[一二三四五六七八九十]+）') { $currentSubsection = $p.Text }
            elseif ($p.Text -match '^表\d+(?:[-－]\d+)?') { $tableTitle = $p.Text }
            $prevParagraph = $p.Text
        }

        $rows = @()
        for ($r = 1; $r -le $table.Rows.Count; $r++) {
            $cells = @()
            for ($c = 1; $c -le $table.Columns.Count; $c++) {
                try {
                    $cellText = Clean-Text $table.Cell($r, $c).Range.Text
                }
                catch {
                    $cellText = ''
                }
                $cells += $cellText
            }
            $rows += ,$cells
        }

        $columnWidths = @()
        for ($c = 1; $c -le $table.Columns.Count; $c++) {
            try {
                $columnWidths += [math]::Round([double]$table.Columns.Item($c).Width, 2)
            }
            catch {
                $columnWidths += $null
            }
        }

        $styleName = ''
        try {
            $styleName = [string]$table.Style.NameLocal
        }
        catch {
            try {
                $styleName = [string]$table.Style
            }
            catch {
                $styleName = ''
            }
        }

        $pageNumber = $null
        try {
            $pageNumber = [int]$range.Information(3)
        }
        catch {
            $pageNumber = $null
        }

        $finalTitle = $tableTitle
        if (-not $finalTitle -and $prevParagraph -match '^表\d+(?:[-－]\d+)?') {
            $finalTitle = $prevParagraph
        }

        $tables += [pscustomobject]@{
            table_index = $i
            page_number = $pageNumber
            chapter = $currentChapter
            section = $currentSection
            subsection = $currentSubsection
            table_title = $finalTitle
            previous_paragraph = $prevParagraph
            next_paragraph = $nextParagraph
            range_start = $startPos
            range_end = $endPos
            row_count = [int]$table.Rows.Count
            column_count = [int]$table.Columns.Count
            header_fields = $(if ($rows.Count -gt 0) { $rows[0] } else { @() })
            style = [pscustomobject]@{
                word_style = $styleName
                allow_auto_fit = [bool]$table.AllowAutoFit
                preferred_width = [string]$table.PreferredWidth
                preferred_width_type = [string]$table.PreferredWidthType
                top_padding = [string]$table.TopPadding
                bottom_padding = [string]$table.BottomPadding
                left_padding = [string]$table.LeftPadding
                right_padding = [string]$table.RightPadding
                borders_enabled = [bool]$table.Borders.Enable
                columns_width_points = $columnWidths
            }
            rows = $rows
        }
    }

    $payload = [pscustomobject]@{
        source_document = $docPath
        extracted_at = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        table_count = $tables.Count
        tables = $tables
    }

    $payload | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $outJson -Encoding UTF8

    $md = New-Object System.Collections.Generic.List[string]
    $md.Add('# 石漕沟案例表格提取结果')
    $md.Add('')
    $md.Add("- 源文件: `$docPath`")
    $md.Add("- 提取时间: `$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')`")
    $md.Add("- 表格总数: `$(($tables.Count))`")
    $md.Add('')

    foreach ($t in $tables) {
        $md.Add("## 表格 $($t.table_index)")
        $md.Add('')
        $md.Add("- 表题: `$($t.table_title)`")
        $md.Add("- 页码: `$($t.page_number)`")
        $md.Add("- 章: `$($t.chapter)`")
        $md.Add("- 节: `$($t.section)`")
        $md.Add("- 小节: `$($t.subsection)`")
        $md.Add("- 上文: `$($t.previous_paragraph)`")
        $md.Add("- 下文: `$($t.next_paragraph)`")
        $md.Add("- 行列: `$($t.row_count) x $($t.column_count)`")
        $md.Add("- 表头字段: `$(([string[]]$t.header_fields -join ' | '))`")
        $md.Add("- Word样式: `$($t.style.word_style)`")
        $md.Add("- 自动调整: `$($t.style.allow_auto_fit)`")
        $md.Add("- 列宽(pt): `$(([object[]]$t.style.columns_width_points -join ', '))`")
        $md.Add('')
        $md.Add('```text')
        foreach ($row in $t.rows) {
            $md.Add(([string[]]$row -join ' | '))
        }
        $md.Add('```')
        $md.Add('')
    }

    $md -join "`r`n" | Set-Content -LiteralPath $outMd -Encoding UTF8

    Write-Host "JSON: $outJson"
    Write-Host "MD: $outMd"
    Write-Host "TABLES: $($tables.Count)"
}
finally {
    if ($doc -ne $null) {
        $doc.Close([ref]$false) | Out-Null
    }
    if ($word -ne $null) {
        $word.Quit() | Out-Null
    }
}
