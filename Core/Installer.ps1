param([ValidateSet('Install','Uninstall')][string]$Action = 'Install')
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$base = Join-Path $env:APPDATA 'Microsoft\AddIns'
$target = Join-Path $base 'ExcelPictureFit_v02.xlam'
$source = Join-Path $PSScriptRoot 'PictureFit.bas'
$eventSource = Join-Path $PSScriptRoot 'PictureFitAppEvents.cls'
$packageVersion = $null
$installedVersion = $null
$ribbon = Join-Path $PSScriptRoot 'customUI.xml'
$stageDir = $null
$excel = $null
$book = $null
$addin = $null
$hadOld = $false
$oldInstalled = $false
$retiredOriginal = $null
$newHash = $null
$oldHash = $null
$swapAttempted = $false
$registrationAttempted = $false
$created = $false
$success = $false
$exitCode = 1
$step = "初始化"
$installerMutex = $null
$ownsMutex = $false

function Close-Book {
    if ($null -ne $script:book) {
        try { $script:book.Close($false) } catch { }
        $script:book = $null
    }
}

# All COM sessions are owned by this installer. Do not terminate user processes.
function Close-ExcelSession {
    Close-Book
    $script:module = $null; $script:eventModule = $null; $script:components = $null; $script:project = $null
    $script:addin = $null; $script:a = $null
    if ($null -ne $script:excel) {
        try { $script:excel.Quit() } catch { Write-Host ('Excel 退出提示：' + $_.Exception.Message) -ForegroundColor Yellow }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:excel) } catch { }
        $script:excel = $null
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

function Assert-ExcelClosed {
    # Allow the installer-owned COM instance a short time to exit naturally.
    for ($i = 0; $i -lt 20; $i++) {
        if (-not (Get-Process -Name EXCEL -ErrorAction SilentlyContinue)) { return }
        Start-Sleep -Milliseconds 500
    }
    throw 'Excel 仍在运行或退出尚未完成。请关闭全部 Excel 窗口；安装程序不会强制结束进程。'
}

function Start-ExcelSession {
    $script:excel = New-Object -ComObject Excel.Application
    if ($null -eq $script:excel) { throw 'Excel.Application 返回空对象。' }
    $script:excel.Visible = $false
    $script:excel.AutomationSecurity = 2
    $script:excel.DisplayAlerts = $false
    $script:book = $script:excel.Workbooks.Add(-4167)
    if ($null -eq $script:book) { throw 'Workbooks.Add 返回空对象。' }
}

function Find-OurAddin {
    # Match the full path only. Never uninstall or replace other add-ins.
    foreach ($item in @($script:excel.AddIns)) {
        if ($item.FullName -ieq $script:target) { return $item }
    }
    return $null
}

function Assert-OurPackage([string]$file) {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($file)
    try {
        $entry = $zip.GetEntry('customUI/customUI.xml')
        if ($null -eq $entry -or $null -eq $zip.GetEntry('xl/vbaProject.bin')) {
            throw '同名文件不是可识别的图片助手加载项；停止操作，不覆盖该文件。'
        }
        $stream = $entry.Open()
        $doc = New-Object System.Xml.XmlDocument
        $doc.XmlResolver = $null
        try { $doc.Load($stream) } finally { $stream.Dispose() }
        $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
        $ns.AddNamespace('ui','http://schemas.microsoft.com/office/2006/01/customui')
        if ($null -eq $doc.SelectSingleNode('//ui:tab[@id="PF2Tab"]/ui:group/ui:button[@onAction="PF2_RibbonAbout"]', $ns)) {
            throw '同名文件的功能区标识不匹配；停止操作，不覆盖该文件。'
        }
        $imageNodes = $doc.SelectNodes('//*[@image]')
        if ($imageNodes.Count -gt 0) {
            $imageRelsEntry = $zip.GetEntry('customUI/_rels/customUI.xml.rels')
            if ($null -eq $imageRelsEntry) { throw '功能区图标关系文件缺失。' }
            $imageRels = New-Object System.Xml.XmlDocument
            $imageRels.XmlResolver = $null
            $rs = $imageRelsEntry.Open()
            try { $imageRels.Load($rs) } finally { $rs.Dispose() }
            $rn = New-Object System.Xml.XmlNamespaceManager($imageRels.NameTable)
            $rn.AddNamespace('r','http://schemas.openxmlformats.org/package/2006/relationships')
            foreach ($im in $imageNodes) {
                $imageId = $im.GetAttribute('image')
                if ($imageId -notmatch '^pfIcon_(paste|single|batch|auto|key|wide|about)$') { throw '未知图标标识。' }
                $expectedTarget = 'images/' + $imageId.Substring(7) + '.png'
                $matched = @($imageRels.SelectNodes('/r:Relationships/r:Relationship', $rn) | Where-Object { $_.GetAttribute('Id') -ceq $imageId })
                if ($matched.Count -ne 1 -or $matched[0].GetAttribute('Target') -cne $expectedTarget -or
                    $matched[0].GetAttribute('Type') -ne 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image' -or
                    $matched[0].GetAttribute('TargetMode') -notin @('', 'Internal')) { throw '功能区图标关系无效。' }
                $imEntry = $zip.GetEntry('customUI/' + $expectedTarget)
                if ($null -eq $imEntry -or $imEntry.Length -lt 24) { throw '功能区图标文件缺失或无效。' }
                $is = $imEntry.Open()
                try {
                    $signature = New-Object byte[] 8
                    $offset = 0
                    while ($offset -lt 8) {
                        $n = $is.Read($signature, $offset, 8 - $offset)
                        if ($n -le 0) { throw '图标文件读取失败。' }
                        $offset += $n
                    }
                    if ([BitConverter]::ToString($signature) -ne '89-50-4E-47-0D-0A-1A-0A') { throw '图标不是 PNG 文件。' }
                } finally { $is.Dispose() }
            }
        }
    } finally { $zip.Dispose() }
}

function Get-VersionFromSource([string]$text) {
    $m = [regex]::Matches($text, '(?m)^\s*PF2_Ping\s*=\s*"(\d+\.\d+\.\d+)"\s*$')
    if ($m.Count -ne 1) { return $null }
    return $m[0].Groups[1].Value
}

function Get-WorkbookVersion($wb) {
    $vb = $null; $component = $null; $export = $null; $dir = $null
    try {
        $vb = $wb.VBProject
        if ($null -eq $vb) { throw '无法读取 VBA 工程。' }
        $component = $vb.VBComponents.Item('PictureFitV2')
        if ($null -eq $component) { throw '图片助手 VBA 模块不存在。' }
        # Export the actual standard module; this avoids COM indexed Lines binding differences.
        $dir = Join-Path ([IO.Path]::GetTempPath()) ('PictureFit_Ver_' + [Guid]::NewGuid().ToString('N'))
        [void](New-Item -ItemType Directory -Path $dir)
        $export = Join-Path $dir 'PictureFit.bas'
        [void]$component.Export($export)
        if (-not (Test-Path -LiteralPath $export -PathType Leaf)) { throw 'VBA 模块导出失败。' }
        $v = Get-VersionFromSource ([IO.File]::ReadAllText($export, [Text.Encoding]::Default))
        if (-not $v) { throw '未找到明确的 PF2_Ping 版本声明。' }
        return $v
    } finally {
        $component = $null; $vb = $null
        if ($dir -and (Test-Path -LiteralPath $dir)) {
            try { Remove-Item -LiteralPath $dir -Recurse -Force } catch { Write-Host "版本检查临时目录未清理：$dir" -ForegroundColor Yellow }
        }
    }
}

function Get-InstalledVersion {
    # Read source in the real installed XLAM. Never run its macros.
    $oldBook = $null; $openedHere = $false
    $previousSecurity = $script:excel.AutomationSecurity
    try {
        $script:excel.AutomationSecurity = 3
        try { $oldBook = $script:excel.Workbooks.Item('ExcelPictureFit_v02.xlam') } catch { }
        if ($null -eq $oldBook) {
            $oldBook = $script:excel.Workbooks.Open($script:target, 0, $true)
            $openedHere = $true
        }
        if ($null -eq $oldBook -or $oldBook.FullName -ine $script:target) { throw '当前加载项路径不匹配。' }
        return (Get-WorkbookVersion $oldBook)
    } finally {
        if ($openedHere -and $null -ne $oldBook) { $oldBook.Close($false) }
        $oldBook = $null
        $script:excel.AutomationSecurity = $previousSecurity
    }
}

function Test-VBAAccess {
    # No registry writes; verify the actual COM object instead of assuming permission.
    $script:project = $null; $script:components = $null
    $script:project = $script:book.VBProject
    if ($null -eq $script:project) { throw 'Workbook.VBProject 返回空对象。' }
    $script:components = $script:project.VBComponents
    if ($null -eq $script:components) { throw 'VBComponents 返回空对象。' }
    $n = $script:components.Count
    if ($null -eq $n -or [int]$n -lt 1) { throw '未取得 VBA 组件数量。' }
    Write-Host ('[通过] VBA 工程访问；VBComponents.Count = ' + $n) -ForegroundColor Green
}

function Confirm-VBAAccess {
    $script:step = '安装前 VBA 工程访问检查'
    Write-Host '正在检查 VBA 工程访问权限（尚未修改或替换加载项）...'
    try { Test-VBAAccess; return } catch {
        Write-Host ('检查未通过：' + $_.Exception.Message) -ForegroundColor Yellow
    }
    Close-ExcelSession
    Assert-ExcelClosed
    Write-Host '请打开 Excel，进入：文件 > 选项 > 信任中心 > 信任中心设置 > 宏设置。' -ForegroundColor Yellow
    Write-Host '临时勾选“信任对 VBA 工程对象模型的访问”，确定后完全关闭 Excel。' -ForegroundColor Yellow
    Write-Host '不要选择“启用所有宏”；若选项灰显或已勾选仍失败，请退出并保留日志。'
    $answer = Read-Host '完成后按 Enter 继续本次安装，输入 Q 退出'
    if ($answer -match '^(?i:q)$') { throw '用户取消安装；旧版未替换。' }
    Assert-ExcelClosed
    Start-ExcelSession
    try { Test-VBAAccess } catch { throw ('重新检查仍未通过：' + $_.Exception.Message + '。请停止安装并保留诊断，不要降低其他安全设置。') }
}

function Restore-Registration([bool]$enable) {
    # Caller ensures Excel is closed before starting a fresh session.
    Start-ExcelSession
    $script:addin = Find-OurAddin
    if ($enable) {
        if ($null -eq $script:addin) { $script:addin = $script:excel.AddIns.Add($script:target, $false) }
        if ($null -eq $script:addin) { throw '恢复加载项注册失败。' }
        if (-not $script:addin.Installed) { $script:addin.Installed = $true }
        if (-not $script:addin.Installed) { throw '未能恢复旧版启用状态。' }
    } elseif ($null -ne $script:addin -and $script:addin.Installed) {
        $script:addin.Installed = $false
        if ($script:addin.Installed) { throw '未能恢复原有停用状态。' }
    }
    Close-ExcelSession
    Assert-ExcelClosed
}

function Add-Ribbon([string]$file, [string]$uiPath) {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::Open($file, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $entry = $zip.GetEntry('_rels/.rels')
        if ($null -eq $entry) { throw 'Invalid XLAM: root relationships missing.' }
        $stream = $entry.Open()
        $rels = New-Object System.Xml.XmlDocument
        $rels.PreserveWhitespace = $true
        try { $rels.Load($stream) } finally { $stream.Dispose() }
        $ns = 'http://schemas.openxmlformats.org/package/2006/relationships'
        $type = 'http://schemas.microsoft.com/office/2006/relationships/ui/extensibility'
        foreach ($r in $rels.DocumentElement.ChildNodes) {
            if ($r.NodeType -eq [System.Xml.XmlNodeType]::Element -and $r.GetAttribute('Type') -eq $type) {
                throw 'Unexpected pre-existing RibbonX relationship.'
            }
        }
        $node = $rels.CreateElement('Relationship', $ns)
        $node.SetAttribute('Id', 'rIdPictureFitV02CustomUI')
        $node.SetAttribute('Type', $type)
        $node.SetAttribute('Target', 'customUI/customUI.xml')
        [void]$rels.DocumentElement.AppendChild($node)
        $entry.Delete()
        $entry = $zip.CreateEntry('_rels/.rels')
        $stream = $entry.Open()
        try { $rels.Save($stream) } finally { $stream.Dispose() }
        $entry = $zip.CreateEntry('customUI/customUI.xml')
        $stream = $entry.Open()
        try {
            $bytes = [IO.File]::ReadAllBytes($uiPath)
            $stream.Write($bytes, 0, $bytes.Length)
        } finally { $stream.Dispose() }
        # Store local custom icons inside the add-in, with explicit internal relationships.
        $assetRoot = Split-Path -Parent $uiPath
        $assetMap = @{'customUI/_rels/customUI.xml.rels' = (Join-Path $assetRoot 'customUI.xml.rels')}
        foreach ($name in @('paste','single','batch','auto','about')) {
            $assetMap['customUI/images/' + $name + '.png'] = Join-Path $assetRoot ('Icons/' + $name + '.png')
        }
        foreach ($part in $assetMap.Keys) {
            if ($null -ne $zip.GetEntry($part)) { throw ('功能区资源已存在：' + $part) }
            $entry = $zip.CreateEntry($part)
            $stream = $entry.Open()
            try {
                $bytes = [IO.File]::ReadAllBytes($assetMap[$part])
                $stream.Write($bytes, 0, $bytes.Length)
            } finally { $stream.Dispose() }
        }
        # XML parts use the default XML content type in Excel packages. Add an
        # explicit default only if the generated workbook did not contain one.
        $entry = $zip.GetEntry('[Content_Types].xml')
        if ($null -eq $entry) { throw 'Invalid XLAM: content types missing.' }
        $ct = New-Object System.Xml.XmlDocument
        $ct.PreserveWhitespace = $true
        $stream = $entry.Open()
        try { $ct.Load($stream) } finally { $stream.Dispose() }
        $hasXml = $false; $hasPng = $false; $ctChanged = $false
        foreach ($r in $ct.DocumentElement.ChildNodes) {
            if ($r.NodeType -ne [System.Xml.XmlNodeType]::Element -or $r.LocalName -ne 'Default') { continue }
            if ($r.GetAttribute('Extension') -eq 'xml') { $hasXml = $true }
            if ($r.GetAttribute('Extension') -eq 'png') {
                if ($r.GetAttribute('ContentType') -ne 'image/png') { throw 'PNG 内容类型不匹配。' }
                $hasPng = $true
            }
        }
        if (-not $hasXml) {
            $d = $ct.CreateElement('Default', $ct.DocumentElement.NamespaceURI)
            $d.SetAttribute('Extension','xml')
            $d.SetAttribute('ContentType','application/xml')
            [void]$ct.DocumentElement.AppendChild($d)
            $ctChanged = $true
        }
        if (-not $hasPng) {
            $d = $ct.CreateElement('Default', $ct.DocumentElement.NamespaceURI)
            $d.SetAttribute('Extension','png')
            $d.SetAttribute('ContentType','image/png')
            [void]$ct.DocumentElement.AppendChild($d)
            $ctChanged = $true
        }
        if ($ctChanged) {
            $entry.Delete()
            $entry = $zip.CreateEntry('[Content_Types].xml')
            $stream = $entry.Open()
            try { $ct.Save($stream) } finally { $stream.Dispose() }
        }
        if ($null -eq $zip.GetEntry('xl/vbaProject.bin')) { throw 'Excel did not save a VBA project.' }
    } finally { $zip.Dispose() }
}

try {
    Write-Host "Excel 图片助手 - $Action" -ForegroundColor Cyan
    # Serialize this installer per Windows user/session. No registry or file lock data is created.
    $sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $installerMutex = [System.Threading.Mutex]::new($false, ('Local\ExcelPictureFit_Installer_' + $sid))
    try { $ownsMutex = $installerMutex.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $ownsMutex = $true }
    if (-not $ownsMutex) { throw '另一个图片助手安装程序正在运行，请勿同时操作。' }
    if (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) {
        throw '请先保存工作并关闭所有 Excel 窗口，然后重新运行。安装程序不会强制关闭 Excel。'
    }
    # An interrupted transaction may have the sole original file in its staging directory.
    # Never start a new upgrade/uninstall that could obscure that original.
    if (Test-Path -LiteralPath $base -PathType Container) {
        foreach ($dir in @(Get-ChildItem -LiteralPath $base -Directory -Force | Where-Object { $_.Name -match '^\.PictureFit_stage_[0-9a-f]{32}$' })) {
            $pendingOriginal = Join-Path $dir.FullName 'original.xlam'
            if (Test-Path -LiteralPath $pendingOriginal) {
                throw ('发现上一次未完成的升级，原加载项仍在：' + $pendingOriginal + '。请勿删除此原文件或继续安装；保留完整日志。')
            }
        }
    }
    if ($Action -eq 'Install') {
        if (-not (Test-Path -LiteralPath $source -PathType Leaf) -or -not (Test-Path -LiteralPath $ribbon -PathType Leaf) -or -not (Test-Path -LiteralPath $eventSource -PathType Leaf)) {
            throw '安装包文件缺失。请完整解压 ZIP 后再运行。'
        }
        foreach ($asset in @('customUI.xml.rels','Icons/paste.png','Icons/single.png','Icons/batch.png','Icons/auto.png','Icons/about.png')) {
            if (-not (Test-Path -LiteralPath (Join-Path $PSScriptRoot $asset) -PathType Leaf)) {
                throw ('安装包图标资源缺失：' + $asset + '。请完整解压 ZIP。')
            }
        }
        $packageVersion = Get-VersionFromSource ([IO.File]::ReadAllText($source))
        if (-not $packageVersion) { throw '安装包版本声明无效。' }
        Write-Host "待安装版本：$packageVersion"
        $hadOld = Test-Path -LiteralPath $target -PathType Leaf
        if ($hadOld) {
            Assert-OurPackage $target
            Write-Host '检测到本机加载项文件；通过权限检查后读取其实际版本。' -ForegroundColor Cyan
            $oldHash = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash
        } elseif (Test-Path -LiteralPath $target) {
            throw '加载项目标路径已存在，但不是普通文件。'
        } else { Write-Host '当前安装版本：未安装（首次安装）' }
    }
    $step = '启动 Excel COM'
    Write-Host '正在启动本机 Excel COM 接口...'
    Start-ExcelSession
    if ($Action -eq 'Uninstall') {
        $step = '取消本加载项注册'
        if (Test-Path -LiteralPath $target -PathType Leaf) { Assert-OurPackage $target }
        $addin = Find-OurAddin
        if ($null -ne $addin -and $addin.Installed) { $addin.Installed = $false }
        if ($null -ne $addin -and $addin.Installed) { throw '未能停用加载项。' }
        Close-ExcelSession
        Assert-ExcelClosed
        $step = '删除本加载项文件'
        if (Test-Path -LiteralPath $target -PathType Leaf) { Remove-Item -LiteralPath $target -Force }
        Write-Host '已停用本加载项并删除文件。已处理的 XLSX 图片不会被删除。' -ForegroundColor Green
        Write-Host '本版不创建旧版备份；此前版本留下的历史备份不自动删除。Excel 可能保留未勾选的历史条目。'
        $success = $true
        $exitCode = 0
    } else {
        foreach ($a in @($excel.AddIns)) {
            if ($a.Installed -and ($a.Name -ieq 'PictureFit.xlam' -or $a.Name -ieq 'ExcelPictureFit.xlam')) {
                throw '检测到早期非 v0.2 系列 PictureFit 已加载。请先在 Excel 加载项管理器中取消勾选该旧版，再关闭 Excel 后重试。'
            }
            if ($a.FullName -ieq $target) { $oldInstalled = [bool]$a.Installed }
        }
        $a = $null
        Write-Host ('Excel 版本：' + $excel.Version + '，Build：' + $excel.Build)
        Confirm-VBAAccess
        # Re-read registration after preflight: it may have restarted Excel.
        foreach ($legacy in @($excel.AddIns)) {
            if ($legacy.Installed -and ($legacy.Name -ieq 'PictureFit.xlam' -or $legacy.Name -ieq 'ExcelPictureFit.xlam')) { throw '检测到早期非本系列加载项已启用，请先手动停用。' }
        }
        $legacy = $null
        $oldInstalled = $false
        $existing = Find-OurAddin
        if ($null -ne $existing) { $oldInstalled = [bool]$existing.Installed }
        $existing = $null
        if ($hadOld) {
            $step = '读取本机实际安装版本'
            try { $installedVersion = Get-InstalledVersion } catch {
                Write-Host ('当前安装版本：无法确认（' + $_.Exception.Message + '）') -ForegroundColor Yellow
            }
            if ($installedVersion) {
                Write-Host "当前安装版本：$installedVersion"
                if ([version]$installedVersion -gt [version]$packageVersion) { throw '检测到更高版本；为避免意外降级，停止安装。' }
                if ($installedVersion -eq $packageVersion) { Write-Host '相同版本：执行修复安装。' }
                else { Write-Host "自动升级：$installedVersion -> $packageVersion" -ForegroundColor Cyan }
            } else { Write-Host '当前版本未知；不猜测旧版本号。升级验证前保留原文件本身。' -ForegroundColor Yellow }
        }
        $step = "准备临时目录"
        # Stage under the same AddIns directory: old/new moves stay on the same volume.
        # The build workbook has a unique name to avoid an open add-in name collision.
        [void](New-Item -ItemType Directory -Force -Path $base)
        $id = [Guid]::NewGuid().ToString('N')
        $stageDir = Join-Path $base ('.PictureFit_stage_' + $id)
        [void](New-Item -ItemType Directory -Path $stageDir)
        $stage = Join-Path $stageDir ('PictureFit_build_' + $id + '.xlam')
        Write-Host '正在生成本机 XLAM 加载项...'
        $step = '导入 VBA 模块 VBComponents.Import'
        Write-Host '正在导入 PictureFit.bas...'
        $module = $components.Import($source)
        if ($null -eq $module) { throw 'VBComponents.Import 返回空对象。' }
        if ($module.Name -ne 'PictureFitV2') { throw 'VBA 模块导入结果不符合预期。' }
        Write-Host '[通过] VBA 模块已导入'
        $step = '导入应用程序事件类'
        Write-Host '正在导入 PictureFitAppEvents.cls...'
        $eventModule = $components.Import($eventSource)
        if ($null -eq $eventModule) { throw '事件类导入返回空对象。' }
        if ($eventModule.Name -ne 'PictureFitAppEvents' -or [int]$eventModule.Type -ne 2) { throw 'VBA 事件类导入结果不符合预期。' }
        Write-Host '[通过] 事件类已导入'
        $step = '校验构建版本'
        $builtVersion = Get-WorkbookVersion $book
        if ($builtVersion -ne $packageVersion) { throw '导入源码版本与安装包版本不一致。' }
        Write-Host "[通过] 构建版本：$builtVersion"
        $step = '保存 XLAM 文件' 
        $book.IsAddin = $true
        $book.SaveAs($stage, 55)
        if (-not (Test-Path -LiteralPath $stage -PathType Leaf)) { throw 'Excel SaveAs 未生成 XLAM 文件。' }
        Write-Host '[通过] XLAM 已生成' 
        Close-Book
        $module = $null; $eventModule = $null; $components = $null; $project = $null
        $step = "写入 RibbonX 功能区"
        Write-Host "正在写入功能区..."
        Add-Ribbon $stage $ribbon
        Write-Host "[通过] 功能区已写入"
        Assert-OurPackage $stage
        $newHash = (Get-FileHash -LiteralPath $stage -Algorithm SHA256).Hash
        $step = '关闭构建 Excel 会话'
        Close-ExcelSession
        Assert-ExcelClosed

        $step = '切换加载项文件（不创建备份）'
        Assert-ExcelClosed
        if ($hadOld) {
            if (-not (Test-Path -LiteralPath $target -PathType Leaf)) { throw '旧文件在安装期间消失，停止升级。' }
            if ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $oldHash) { throw '旧文件在安装期间发生变化，停止升级。' }
            $retiredOriginal = Join-Path $stageDir 'original.xlam'
            # Relocate the sole original, not a copy or historical backup. Set the
            # flag before moving so a failing second move can still be rolled back.
            $swapAttempted = $true
            [IO.File]::Move($target, $retiredOriginal)
            if ((Get-FileHash -LiteralPath $retiredOriginal -Algorithm SHA256).Hash -ne $oldHash) { throw '原文件校验失败，停止升级。' }
            [IO.File]::Move($stage, $target)
        } else {
            # Move does not overwrite a file that appeared after initial detection.
            [IO.File]::Move($stage, $target)
            $created = $true
        }
        if ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $newHash) { throw '新文件校验失败。' }
        Write-Host '[通过] 新加载项文件已就位'

        $step = '启动 Excel 并注册新版加载项'
        Assert-ExcelClosed
        Start-ExcelSession
        $addin = Find-OurAddin
        $registrationAttempted = $true
        if ($null -eq $addin) { $addin = $excel.AddIns.Add($target, $false) }
        if ($null -eq $addin) { throw 'AddIns.Add 返回空对象。' }
        if ($addin.FullName -ine $target) { throw 'Excel 返回的加载项路径不匹配。' }
        if (-not $addin.Installed) { $addin.Installed = $true }
        if (-not $addin.Installed) { throw 'Excel 未能启用加载项。' }
        # Installed=True does not necessarily mean a COM-started Excel session
        # has opened the add-in workbook. Open it if necessary (Microsoft docs).
        $step = '确认加载项工作簿已加载'
        $loaded = $null
        try { $loaded = $excel.Workbooks.Item('ExcelPictureFit_v02.xlam') } catch { }
        if ($null -eq $loaded) { $loaded = $excel.Workbooks.Open($target) }
        if ($null -eq $loaded) { throw '加载项工作簿未打开。' }
        if ($loaded.FullName -ine $target) { throw '实际加载的工作簿路径不匹配。' }
        $step = '读取已加载的真实版本'
        $verifiedVersion = $null
        try { $verifiedVersion = Get-WorkbookVersion $loaded } catch {
            Write-Host ('无法再次读取已加载 VBA 源码：' + $_.Exception.Message) -ForegroundColor Yellow
        }
        if ($verifiedVersion) {
            if ($verifiedVersion -ne $packageVersion) { throw '已加载文件版本与待安装版本不一致。' }
            Write-Host "[通过] 当前已加载版本：$verifiedVersion" -ForegroundColor Green
        } else {
            Write-Host "已安装文件与已检查源码构建版本 $builtVersion 的 SHA256 一致；当前已加载版本仍待 Excel 界面验证。" -ForegroundColor Yellow
        }
        $loaded = $null
        # The security policy of a noninteractive COM session can block VBA
        # even when registration and the package are valid. Do not run VBA
        # here, and do not lower AutomationSecurity or alter Trust Center.
        Write-Host '[通过] 加载项已注册并打开，文件路径正确。'
        Write-Host '后台安装不执行宏；请在正常打开的 Excel 中验证功能。' -ForegroundColor Yellow
        $step = '关闭验证 Excel 会话'
        Close-ExcelSession
        Assert-ExcelClosed
        $step = '提交升级并删除原文件'
        # Commit only after the new file and registration checks and COM shutdown.
        if ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $newHash) { throw '提交前新文件校验失败。' }
        if ($hadOld) {
            if (-not (Test-Path -LiteralPath $retiredOriginal -PathType Leaf)) { throw '提交前原文件不见了。' }
            [IO.File]::Delete($retiredOriginal)
        }
        $success = $true
        $exitCode = 0
        if ($hadOld) {
            Write-Host '自动升级完成，文件及注册检查通过；未创建旧版备份，宏运行待验证。' -ForegroundColor Green
        } else {
            Write-Host '安装完成，文件及注册检查通过；宏运行待验证。' -ForegroundColor Green
        }
        if ($verifiedVersion) { Write-Host "安装后实际读取版本：$verifiedVersion" }
        else { Write-Host "安装文件的构建版本：$builtVersion；已加载版本未能从源码读取，请在正常启动 Excel 后确认。" }
        Write-Host '恢复临时开启的 VBA 工程访问权限，重启 Excel，在图片助手 > 关于插件中确认版本并测试功能。' 
        Write-Host '普通 Ctrl+C / Ctrl+V 不接管。请恢复临时开启的 VBA 工程访问权限。'
        Write-Host "加载项位置：$target"
    }
} catch {
    Write-Host "`n操作未完成：$($_.Exception.Message)" -ForegroundColor Red
    Write-Host "失败阶段：$step" -ForegroundColor Yellow
    Write-Host ("报错行号：" + $_.InvocationInfo.ScriptLineNumber) -ForegroundColor Yellow
    Write-Host ("异常类型：" + $_.Exception.GetType().FullName) -ForegroundColor Yellow
    Write-Host ("错误 ID：" + $_.FullyQualifiedErrorId) -ForegroundColor Yellow
    Write-Host ("报错代码：" + $_.InvocationInfo.Line) -ForegroundColor Yellow
    Write-Host '若仍未成功，请复制整个诊断输出。' -ForegroundColor Yellow
    $loaded = $null
    Close-ExcelSession
    if ($Action -eq 'Install' -and -not $success) {
        if ($hadOld -and $swapAttempted) {
            Write-Host '新版安装或注册检查失败，正在尝试恢复旧版。' -ForegroundColor Yellow
            try {
                Assert-ExcelClosed
                if ($retiredOriginal -and (Test-Path -LiteralPath $retiredOriginal -PathType Leaf)) {
                    if ((Get-FileHash -LiteralPath $retiredOriginal -Algorithm SHA256).Hash -ne $oldHash) { throw '原文件校验失败；保留原文件，不覆盖其他文件。' }
                    if (Test-Path -LiteralPath $target) {
                        if (-not (Test-Path -LiteralPath $target -PathType Leaf) -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $newHash) {
                            throw '目标文件不是本次生成的新版，拒绝删除或覆盖。'
                        }
                        [IO.File]::Delete($target)
                    }
                    [IO.File]::Move($retiredOriginal, $target)
                }
                # If the first move itself failed, the old file should still be at target.
                if (-not (Test-Path -LiteralPath $target -PathType Leaf) -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $oldHash) {
                    throw '未能确认原文件已恢复。'
                }
                Write-Host '[通过] 旧版文件已恢复。' -ForegroundColor Green
                if ($registrationAttempted) { Restore-Registration $oldInstalled }
                Write-Host '已恢复旧版文件及原启用状态。升级未完成。' -ForegroundColor Green
            } catch {
                Write-Host ('自动回滚未完全完成：' + $_.Exception.Message) -ForegroundColor Red
                if ($retiredOriginal -and (Test-Path -LiteralPath $retiredOriginal)) {
                    Write-Host "请勿删除原文件：$retiredOriginal" -ForegroundColor Yellow
                }
                Write-Host "原加载项路径：$target" -ForegroundColor Yellow
                Write-Host '请关闭 Excel 后保留本日志，以便恢复。' -ForegroundColor Yellow
            }
        } elseif ($created) {
            try {
                Assert-ExcelClosed
                if ($registrationAttempted) { Restore-Registration $false }
                if (Test-Path -LiteralPath $target) {
                    if (-not (Test-Path -LiteralPath $target -PathType Leaf) -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $newHash) { throw '目标文件发生变化，拒绝删除。' }
                    [IO.File]::Delete($target)
                }
                Write-Host '首次安装失败，已清理本次生成的加载项。' -ForegroundColor Yellow
            } catch {
                Write-Host ('首次安装清理未完成：' + $_.Exception.Message) -ForegroundColor Yellow
            }
        } elseif ($hadOld) {
            Write-Host '尚未替换旧版文件，旧版保留。' -ForegroundColor Yellow
        }
        Write-Host '若临时开启了 VBA 工程访问权限，请恢复原设置。'
    }
} finally {
    $loaded = $null
    Close-ExcelSession
    if ($stageDir -and (Test-Path -LiteralPath $stageDir)) {
        if ($retiredOriginal -and (Test-Path -LiteralPath $retiredOriginal)) {
            # Never remove the sole old original even if rollback itself fails.
            Write-Host "原文件仍在，保留未完成事务目录：$stageDir" -ForegroundColor Yellow
        } else {
            try { Remove-Item -LiteralPath $stageDir -Recurse -Force } catch { Write-Host "临时目录未清理：$stageDir" -ForegroundColor Yellow }
        }
    }
    if ($ownsMutex -and $null -ne $installerMutex) { try { $installerMutex.ReleaseMutex() } catch { } }
    if ($null -ne $installerMutex) { $installerMutex.Dispose() }
}
exit $exitCode
