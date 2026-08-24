@echo off
goto :BATCH_START

# POWERSHELL_PAYLOAD_START
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms

try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
$headless = $env:WORD_PDF_HEADLESS -eq '1'

$scriptPath = [System.IO.Path]::GetFullPath($env:WORD_PDF_CONVERTER)
$folder = [System.IO.Path]::GetDirectoryName($scriptPath)
$logPath = Join-Path $folder 'Word转PDF_失败日志.txt'
$supportedExtensions = @('.doc', '.docx', '.docm')

$files = @(Get-ChildItem -LiteralPath $folder -File | Where-Object {
    $supportedExtensions -contains $_.Extension.ToLowerInvariant() -and
    -not $_.Name.StartsWith('~$')
} | Sort-Object Name)

if ($env:WORD_PDF_LIMIT_ONE -eq '1' -and $files.Count -gt 1) {
    $files = @($files | Select-Object -First 1)
}

if ($env:WORD_PDF_ARGS -eq '--self-test' -or $env:WORD_PDF_SELFTEST -eq '1') {
    Write-Output "WORD_PDF_SELF_TEST_OK folder=$folder files=$($files.Count)"
    exit 0
}

if ($files.Count -eq 0) {
    if ($headless) {
        Write-Output '当前文件夹中没有找到 Word 文件。'
    } else {
        [void][System.Windows.Forms.MessageBox]::Show(
            "当前文件夹中没有找到 Word 文件。`n`n支持格式：.doc、.docx、.docm",
            'Word 转 PDF',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
    }
    exit 0
}

$targets = @($files | ForEach-Object { Join-Path $folder ($_.BaseName + '.pdf') })
$duplicateTargets = @($targets | Group-Object { $_.ToLowerInvariant() } | Where-Object Count -gt 1)
$existingTargets = @($targets | Where-Object { Test-Path -LiteralPath $_ })
$conflictMode = 'skip'

if (($existingTargets.Count -gt 0 -or $duplicateTargets.Count -gt 0) -and -not $headless) {
    $conflictText = @(
        '检测到同名 PDF，或多个 Word 文件会生成相同名称的 PDF。'
        ''
        '“是”：覆盖同名 PDF'
        '“否”：跳过同名 PDF'
        '“取消”：停止转换'
    ) -join "`n"

    $choice = [System.Windows.Forms.MessageBox]::Show(
        $conflictText,
        '请选择同名文件处理方式',
        [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )

    if ($choice -eq [System.Windows.Forms.DialogResult]::Cancel) { exit 0 }
    if ($choice -eq [System.Windows.Forms.DialogResult]::Yes) { $conflictMode = 'overwrite' }
}

$word = $null
$spawnedPids = @()
$successCount = 0
$skipCount = 0
$failures = New-Object System.Collections.Generic.List[string]

try {
    try {
        # 关键：必须新建一个专用的自动化实例。
        # 绝不能用 Marshal::GetActiveObject 挂到用户已打开的交互式 Word，
        # 那样 ExportAsFixedFormat 会永久挂起：不报错、不返回、也不产出 PDF。
        Write-Host '正在启动独立的 Word 自动化实例……'
        $pidsBefore = @(Get-Process winword -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
        $word = New-Object -ComObject Word.Application
        $pidsAfter = @(Get-Process winword -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
        $spawnedPids = @($pidsAfter | Where-Object { $pidsBefore -notcontains $_ })

        $word.Visible = $false
        $word.DisplayAlerts = 0
        try { $word.Options.UpdateLinksAtOpen = $false } catch {}
        try { $word.Options.ConfirmConversions = $false } catch {}
        Write-Host '实例已就绪。首个文件可能需要 30-60 秒，请耐心等待。'
    } catch {
        throw "无法启动 Microsoft Word 自动化实例。请确认桌面版 Word 已正确安装。`n`n$($_.Exception.Message)"
    }

    for ($index = 0; $index -lt $files.Count; $index++) {
        $source = $files[$index]
        # [string] 强制转换是必须的：Join-Path 是 cmdlet，返回的是 PSObject 包装的
        # 字符串。把它直接传给后期绑定的 COM 调用（ExportAsFixedFormat / SaveAs2），
        # Word 会永久挂起——不报错、不返回、也不产出 PDF。
        $target = [string](Join-Path $folder ($source.BaseName + '.pdf'))
        $sourcePath = [string]$source.FullName
        $number = $index + 1
        Write-Host "[$number/$($files.Count)] 正在转换：$($source.Name)"

        if ((Test-Path -LiteralPath $target) -and $conflictMode -eq 'skip') {
            Write-Host '              已跳过：同名 PDF 已存在' -ForegroundColor Yellow
            $skipCount++
            continue
        }

        $document = $null
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            if ((Test-Path -LiteralPath $target) -and $conflictMode -eq 'overwrite') {
                Remove-Item -LiteralPath $target -Force
            }
            $document = $word.Documents.Open($sourcePath, $false, $true, $false)
            Write-Host "              文档已打开（$([int]$sw.Elapsed.TotalSeconds)s），正在导出 PDF……"

            # 跟随 Word 打开文档后的默认审阅显示状态：
            # - 当前可见的修订/批注存在时，导出“包含标记”的 PDF；
            # - 当前为无标记视图，或文档没有审阅标记时，导出清洁版 PDF。
            # 不按文件名猜测，也不改变文档中保存的显示筛选和最终/原始视图。
            $includeMarkup = $false
            try {
                $view = $document.ActiveWindow.View
                $reviewDisplayOn = [bool]$view.ShowRevisionsAndComments
                $visibleRevisions = (
                    $document.Revisions.Count -gt 0 -and
                    $reviewDisplayOn -and
                    ([bool]$view.ShowInsertionsAndDeletions -or [bool]$view.ShowFormatChanges)
                )
                $visibleComments = (
                    $document.Comments.Count -gt 0 -and
                    $reviewDisplayOn -and
                    [bool]$view.ShowComments
                )
                $includeMarkup = [bool]($visibleRevisions -or $visibleComments)
            } catch {
                # 少数受保护或特殊格式的文档可能无法读取窗口视图；
                # 此时退回 Document.ShowRevisions，仍以 Word 的文档状态为准。
                $includeMarkup = [bool](
                    $document.ShowRevisions -and
                    ($document.Revisions.Count -gt 0 -or $document.Comments.Count -gt 0)
                )
            }

            $exportItem = [int]0 # wdExportDocumentContent
            if ($includeMarkup) {
                $document.PrintRevisions = $true
                $exportItem = [int]7 # wdExportDocumentWithMarkup
                Write-Host '              导出模式：跟随 Word，包含当前可见的修订标记' -ForegroundColor Cyan
            } else {
                $document.PrintRevisions = $false
                Write-Host '              导出模式：跟随 Word，清洁版' -ForegroundColor Cyan
            }

            # 参数 8（Item）必须显式传入；只传前两个参数时，Word 会默认丢弃修订标记。
            $document.ExportAsFixedFormat(
                $target,
                [int]17,    # wdExportFormatPDF
                [bool]$false,
                [int]0,     # wdExportOptimizeForPrint
                [int]0,     # wdExportAllDocument
                [int]1,
                [int]1,
                $exportItem
            )
            $successCount++
            Write-Host "              已生成：$($source.BaseName).pdf（耗时 $([int]$sw.Elapsed.TotalSeconds)s）" -ForegroundColor Green
        } catch {
            $message = "$($source.Name)：$($_.Exception.Message)"
            $failures.Add($message)
            Write-Host "              转换失败：$($_.Exception.Message)" -ForegroundColor Red
        } finally {
            if ($null -ne $document) {
                try { [void]$document.Close(0) } catch {}
                try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) } catch {}
            }
        }
    }
} catch {
    if ($headless) {
        Write-Host $_.Exception.Message -ForegroundColor Red
    } else {
        [void][System.Windows.Forms.MessageBox]::Show(
            $_.Exception.Message,
            'Word 转 PDF - 无法运行',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
    }
    exit 1
} finally {
    if ($null -ne $word) {
        try { $word.Quit(0) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    # 只清理本脚本自己拉起来的进程，绝不碰用户原本开着的 Word。
    if ($spawnedPids.Count -gt 0) {
        Start-Sleep -Milliseconds 1500
        foreach ($stalePid in $spawnedPids) {
            $leftover = Get-Process -Id $stalePid -ErrorAction SilentlyContinue
            if ($null -ne $leftover -and $leftover.ProcessName -eq 'WINWORD') {
                try { Stop-Process -Id $stalePid -Force -ErrorAction SilentlyContinue } catch {}
            }
        }
    }
}

if ($failures.Count -gt 0) {
    $logLines = @(
        ''
        ('=' * 60)
        "运行时间：$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
        "文件夹：$folder"
        '失败文件：'
    ) + @($failures)
    Add-Content -LiteralPath $logPath -Value $logLines -Encoding UTF8
}

$summary = @(
    '转换完成。'
    ''
    "成功：$successCount"
    "跳过：$skipCount"
    "失败：$($failures.Count)"
) -join "`n"

if ($failures.Count -gt 0) { $summary += "`n`n失败详情已写入：`n$logPath" }

$summaryIcon = if ($failures.Count -eq 0) {
    [System.Windows.Forms.MessageBoxIcon]::Information
} else {
    [System.Windows.Forms.MessageBoxIcon]::Warning
}

if ($headless) {
    Write-Output $summary
} else {
    [void][System.Windows.Forms.MessageBox]::Show(
        $summary,
        'Word 转 PDF',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        $summaryIcon
    )
    try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('"{0}"' -f $folder) } catch {}
}
exit 0
# POWERSHELL_PAYLOAD_END

:BATCH_START
chcp 65001 >nul
setlocal
set "WORD_PDF_CONVERTER=%~f0"
set "WORD_PDF_ARGS=%*"
title Word 转 PDF

powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -Command "$p=$env:WORD_PDF_CONVERTER; $t=[IO.File]::ReadAllText($p,[Text.Encoding]::UTF8); $s='# POWER'+'SHELL_PAYLOAD_START'; $e='# POWER'+'SHELL_PAYLOAD_END'; $a=$t.IndexOf($s)+$s.Length; $b=$t.IndexOf($e,$a); if($a -lt $s.Length -or $b -lt 0){throw 'PowerShell payload not found.'}; $code=$t.Substring($a,($b-$a)); & ([scriptblock]::Create($code))"
set "WORD_PDF_EXIT=%ERRORLEVEL%"

if not "%WORD_PDF_EXIT%"=="0" (
    echo.
    echo 程序异常结束。按任意键关闭窗口……
    pause >nul
)

exit /b %WORD_PDF_EXIT%
