Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Windows.Forms

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$photoshopExecutable = 'E:\PS\Adobe Photoshop 2025\Photoshop.exe'
$photoshopProgId = 'Photoshop.Application.190'
$expectedPhotoshopVersionPrefix = '26.'
$assetRoot = Join-Path $root '素材与成品'
$templateFolder = Join-Path $assetRoot '01_模板'
$infoFolder = Join-Path $assetRoot '02_信息表'
$imageFolder = Join-Path $assetRoot '03_替换图'
$vehicleImageFolder = Join-Path $imageFolder 'JH车型模板'
$outputFolder = Join-Path $assetRoot '04_替换完成源文件'
$externalPackageRoot = Join-Path $assetRoot '05_外部投放模板包'
$externalTemplateFolder = Join-Path $externalPackageRoot '01_模板'
$externalInfoFolder = Join-Path $externalPackageRoot '02_信息表'
$externalImageFolder = Join-Path $externalPackageRoot '03_替换图'
$taskFolder = Join-Path $root '运行记录\任务提交记录'
$runner = Join-Path $root '运行PS画板批量替换.ps1'
$individualPsdRunner = Join-Path $root '运行独立PSD批量替换.ps1'
$appIconPath = Join-Path $root '启动资源\ReplaceBatch.ico'
$appPathSettingsFile = Join-Path $root '工具配置\app-file-paths.json'
$templatePath = Join-Path $templateFolder '5P普通款.psb'
$vehicleTemplatePath = Join-Path $templateFolder 'JH车型模板.psb'
$sizeTemplatePath = Join-Path $templateFolder '尺寸图模板.psb'
$siliconeTemplateSourceFolder = 'E:\工作项目 店铺分类\5plus\硅胶套装新品套版2026.9.22'
$infoWorkbook = Join-Path $infoFolder '5P普通款批量替换信息表.xlsx'
$vehicleInfoWorkbook = Join-Path $infoFolder 'JH车型模板批量替换信息表.xlsx'
$sizeInfoWorkbook = Join-Path $infoFolder '尺寸图模板批量替换信息表.xlsx'
$script:activeTemplateKey = 'vehicle'
# 直接选择模板模式：只保存路径，不移动、不修改任何模板或信息表。
$script:selectedDirectTemplatePath = ''

New-Item -ItemType Directory -Path $templateFolder, $infoFolder, $imageFolder, $vehicleImageFolder, $outputFolder, $taskFolder, $externalPackageRoot, $externalTemplateFolder, $externalInfoFolder, $externalImageFolder -Force | Out-Null

function Get-AppPathSettingText {
    param($Settings, [string]$Name)

    if ($null -eq $Settings) { return '' }
    $property = $Settings.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return '' }
    return ([string]$property.Value).Trim()
}

function Set-ExternalPackageRoot {
    param([string]$Path)

    $resolved = [System.IO.Path]::GetFullPath($Path)
    $script:externalPackageRoot = $resolved
    $script:externalTemplateFolder = Join-Path $resolved '01_模板'
    $script:externalInfoFolder = Join-Path $resolved '02_信息表'
    $script:externalImageFolder = Join-Path $resolved '03_替换图'
    New-Item -ItemType Directory -Path $script:externalPackageRoot, $script:externalTemplateFolder, $script:externalInfoFolder, $script:externalImageFolder -Force | Out-Null
}

function Save-AppPathSettings {
    try {
        $settings = [ordered]@{
            legacyTemplatePath = $templatePath
            vehicleTemplatePath = $vehicleTemplatePath
            sizeTemplatePath = $sizeTemplatePath
            legacyInfoWorkbook = $infoWorkbook
            vehicleInfoWorkbook = $vehicleInfoWorkbook
            sizeInfoWorkbook = $sizeInfoWorkbook
            legacyImageFolder = $imageFolder
            vehicleImageFolder = $vehicleImageFolder
            outputFolder = $outputFolder
            externalPackageRoot = $externalPackageRoot
            directTemplatePath = $script:selectedDirectTemplatePath
        }
        $utf8Bom = New-Object System.Text.UTF8Encoding($true)
        [System.IO.File]::WriteAllText($appPathSettingsFile, ($settings | ConvertTo-Json -Depth 3), $utf8Bom)
    }
    catch { throw "无法保存 App 文件位置设置：$($_.Exception.Message)" }
}

function Import-AppPathSettings {
    if (-not (Test-Path -LiteralPath $appPathSettingsFile -PathType Leaf)) { return }
    try {
        $settings = Get-Content -LiteralPath $appPathSettingsFile -Raw -Encoding UTF8 | ConvertFrom-Json
        $fileMappings = @(
            @('legacyTemplatePath', 'templatePath'), @('vehicleTemplatePath', 'vehicleTemplatePath'), @('sizeTemplatePath', 'sizeTemplatePath'),
            @('legacyInfoWorkbook', 'infoWorkbook'), @('vehicleInfoWorkbook', 'vehicleInfoWorkbook'), @('sizeInfoWorkbook', 'sizeInfoWorkbook')
        )
        foreach ($mapping in $fileMappings) {
            $value = Get-AppPathSettingText -Settings $settings -Name $mapping[0]
            if (-not [string]::IsNullOrWhiteSpace($value) -and (Test-Path -LiteralPath $value -PathType Leaf)) {
                Set-Variable -Name $mapping[1] -Scope Script -Value ([System.IO.Path]::GetFullPath($value))
            }
        }
        $folderMappings = @(@('legacyImageFolder', 'imageFolder'), @('vehicleImageFolder', 'vehicleImageFolder'), @('outputFolder', 'outputFolder'))
        foreach ($mapping in $folderMappings) {
            $value = Get-AppPathSettingText -Settings $settings -Name $mapping[0]
            if (-not [string]::IsNullOrWhiteSpace($value)) {
                $resolved = [System.IO.Path]::GetFullPath($value)
                New-Item -ItemType Directory -Path $resolved -Force | Out-Null
                Set-Variable -Name $mapping[1] -Scope Script -Value $resolved
            }
        }
        $externalRoot = Get-AppPathSettingText -Settings $settings -Name 'externalPackageRoot'
        if (-not [string]::IsNullOrWhiteSpace($externalRoot)) { Set-ExternalPackageRoot -Path $externalRoot }
        $directTemplate = Get-AppPathSettingText -Settings $settings -Name 'directTemplatePath'
        if (-not [string]::IsNullOrWhiteSpace($directTemplate) -and (Test-Path -LiteralPath $directTemplate -PathType Leaf) -and ([System.IO.Path]::GetExtension($directTemplate).ToLowerInvariant() -in @('.psd','.psb'))) {
            $script:selectedDirectTemplatePath = [System.IO.Path]::GetFullPath($directTemplate)
        }
    }
    catch {
        # A malformed optional settings file must never block the offline app.
    }
}

Import-AppPathSettings

function New-QueueRow {
    param([int]$Sequence)
    [pscustomobject]@{
        Sequence = $Sequence
        VehicleImage = ''
        Brand = ''
        Model = ''
        Year = ''
        AdditionalInfo = ''
        VehicleFit = 'fit'
        Car1Image = ''
        Car2Image = ''
        ArtboardName = ''
        SizeTitle = ''
        RearWiper1 = ''
        FrontWiper1 = ''
        FrontWiper2 = ''
        External1 = ''
        External2 = ''
        External3 = ''
        External4 = ''
        External5 = ''
        External6 = ''
        External7 = ''
        External8 = ''
    }
}

function Update-Sequence {
    param($Queue)
    for ($index = 0; $index -lt $Queue.Count; $index++) { $Queue[$index].Sequence = $index + 1 }
}

function Read-OpenXmlEntry {
    param($Archive, [string]$EntryName)
    $entry = $Archive.GetEntry($EntryName)
    if ($null -eq $entry) { return $null }
    $stream = $entry.Open()
    try {
        $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8, $true)
        try { return [xml]$reader.ReadToEnd() }
        finally { $reader.Dispose() }
    }
    finally { $stream.Dispose() }
}

function Get-XlsxCellText {
    param($Cell, [string[]]$SharedStrings)
    if ($null -eq $Cell) { return '' }
    $type = [string]$Cell.GetAttribute('t')
    $valueNode = @($Cell.ChildNodes | Where-Object { $_.LocalName -eq 'v' }) | Select-Object -First 1
    if ($type -eq 's') {
        $indexText = if ($null -eq $valueNode) { '' } else { [string]$valueNode.InnerText }
        if ([string]::IsNullOrWhiteSpace($indexText)) { return '' }
        return [string]$SharedStrings[[int]$indexText]
    }
    if ($type -eq 'inlineStr') {
        $inlineNode = @($Cell.ChildNodes | Where-Object { $_.LocalName -eq 'is' }) | Select-Object -First 1
        if ($null -eq $inlineNode) { return '' }
        return [string]$inlineNode.InnerText
    }
    if ($null -eq $valueNode) { return '' }
    return [string]$valueNode.InnerText
}

function Test-XlsxHasTaskSectionMarker {
    param($SheetData, [string[]]$SharedStrings)
    foreach ($rowNode in @($SheetData.ChildNodes | Where-Object { $_.LocalName -eq 'row' })) {
        foreach ($cell in @($rowNode.ChildNodes | Where-Object { $_.LocalName -eq 'c' })) {
            $column = [regex]::Match([string]$cell.GetAttribute('r'), '^[A-Z]+').Value
            if ($column -eq 'A' -and (Get-XlsxCellText $cell $SharedStrings).Trim() -like '新任务填写区*') { return $true }
        }
    }
    return $false
}

function Resolve-XlsxImagePath {
    param([string]$ImageValue, [string]$PreferredFolder, [string]$WorkbookPath)
    # Importing an externally selected table must not depend on the PNGs already
    # being copied into the portable package. Prefer an explicit existing path,
    # then the package folder, then the XLSX's own folder. Final generation
    # performs the final file-existence validation.
    $ImageValue = $ImageValue.Trim()
    if ([string]::IsNullOrWhiteSpace($ImageValue)) { return '' }
    if ([System.IO.Path]::GetExtension($ImageValue).ToLowerInvariant() -ne '.png') { throw "图片必须为 PNG：$ImageValue" }
    if ([System.IO.Path]::IsPathRooted($ImageValue) -and (Test-Path -LiteralPath $ImageValue -PathType Leaf)) { return [System.IO.Path]::GetFullPath($ImageValue) }
    $relativeToWorkbook = Join-Path (Split-Path -Parent $WorkbookPath) $ImageValue
    if (Test-Path -LiteralPath $relativeToWorkbook -PathType Leaf) { return [System.IO.Path]::GetFullPath($relativeToWorkbook) }
    $fileName = [System.IO.Path]::GetFileName($ImageValue)
    $preferredPath = Join-Path $PreferredFolder $fileName
    if (Test-Path -LiteralPath $preferredPath -PathType Leaf) { return $preferredPath }
    $adjacentPath = Join-Path (Split-Path -Parent $WorkbookPath) $fileName
    if (Test-Path -LiteralPath $adjacentPath -PathType Leaf) { return $adjacentPath }
    return $preferredPath
}

function Read-XlsxInfoRows {
    param([string]$WorkbookPath)
    if (-not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) { throw "未找到 XLSX 信息表：$WorkbookPath" }
    $fileStream = New-Object System.IO.FileStream($WorkbookPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $archive = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    try {
        $sharedStrings = [System.Collections.Generic.List[string]]::new()
        $sharedXml = Read-OpenXmlEntry $archive 'xl/sharedStrings.xml'
        if ($null -ne $sharedXml) {
            foreach ($item in @($sharedXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'si' })) { [void]$sharedStrings.Add([string]$item.InnerText) }
        }
        $sheetXml = Read-OpenXmlEntry $archive 'xl/worksheets/sheet1.xml'
        if ($null -eq $sheetXml) { throw 'XLSX 缺少第一个工作表。' }
        $sheetData = @($sheetXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'sheetData' }) | Select-Object -First 1
        if ($null -eq $sheetData) { throw 'XLSX 中没有可读取的数据行。' }
        $hasTaskSectionMarker = Test-XlsxHasTaskSectionMarker -SheetData $sheetData -SharedStrings $sharedStrings
        $taskSectionSeen = $false
        $headerFound = $false
        $legacyUsesAdditionalInfo = $true
        $jobs = [System.Collections.Generic.List[object]]::new()
        foreach ($rowNode in @($sheetData.ChildNodes | Where-Object { $_.LocalName -eq 'row' })) {
            $values = @{ A = ''; B = ''; C = ''; D = ''; E = '' }
            foreach ($cell in @($rowNode.ChildNodes | Where-Object { $_.LocalName -eq 'c' })) {
                $column = [regex]::Match([string]$cell.GetAttribute('r'), '^[A-Z]+').Value
                if ($values.ContainsKey($column)) { $values[$column] = (Get-XlsxCellText $cell $sharedStrings).Trim() }
            }
            if ($values.A -like '新任务填写区*') { $taskSectionSeen = $true; continue }
            if (-not $headerFound) {
                if ((-not $hasTaskSectionMarker -or $taskSectionSeen) -and $values.A -eq '图片实际文件名' -and $values.B -eq '品牌' -and $values.C -eq '型号' -and $values.D -eq '年份' -and ($values.E -eq '附加信息' -or $values.E -eq '生成画板命名')) { $headerFound = $true; $legacyUsesAdditionalInfo = $values.E -eq '附加信息' }
                continue
            }
            if ($values.A -like '提交说明*' -or $values.A -like '填写完成后*') { break }
            $allValues = @($values.A,$values.B,$values.C,$values.D,$values.E)
            if (@($allValues | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -eq 0) { continue }
            # WPS may populate unused table rows with the same numeric cached
            # value (for example “29”) in all input cells.  It is not a user
            # task and must not be treated as a missing image or text error.
            if ($values.A -match '^\d+$' -and $values.A -eq $values.B -and $values.A -eq $values.C -and $values.A -eq $values.D -and ([string]::IsNullOrWhiteSpace($values.E) -or $values.A -eq $values.E)) { continue }
            $rowNumber = [string]$rowNode.r
            $imagePath = Resolve-XlsxImagePath -ImageValue $values.A -PreferredFolder $imageFolder -WorkbookPath $WorkbookPath
            $additionalInfo = if ($legacyUsesAdditionalInfo) { $values.E } else { '' }
            [void]$jobs.Add([pscustomobject]@{ VehicleImage = $imagePath; Brand = $values.B; Model = $values.C; Year = $values.D; AdditionalInfo = $additionalInfo; VehicleFit = 'fit' })
        }
        if (-not $headerFound) { throw '未识别到旧模板标题行。需要：图片实际文件名、品牌、型号、年份，以及附加信息或生成画板命名。' }
        return @($jobs)
    }
    finally {
        $archive.Dispose()
        $fileStream.Dispose()
    }
}

function Read-VehicleTemplateXlsxRows {
    param([string]$WorkbookPath)
    if (-not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) { throw "未找到 XLSX 信息表：$WorkbookPath" }
    $fileStream = New-Object System.IO.FileStream($WorkbookPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $archive = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    try {
        $sharedStrings = [System.Collections.Generic.List[string]]::new()
        $sharedXml = Read-OpenXmlEntry $archive 'xl/sharedStrings.xml'
        if ($null -ne $sharedXml) { foreach ($item in @($sharedXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'si' })) { [void]$sharedStrings.Add([string]$item.InnerText) } }
        $sheetXml = Read-OpenXmlEntry $archive 'xl/worksheets/sheet1.xml'
        if ($null -eq $sheetXml) { throw 'XLSX 缺少第一个工作表。' }
        $sheetData = @($sheetXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'sheetData' }) | Select-Object -First 1
        if ($null -eq $sheetData) { throw 'XLSX 中没有可读取的数据行。' }
        $hasTaskSectionMarker = Test-XlsxHasTaskSectionMarker -SheetData $sheetData -SharedStrings $sharedStrings
        $taskSectionSeen = $false; $headerFound = $false; $jobs = [System.Collections.Generic.List[object]]::new()
        foreach ($rowNode in @($sheetData.ChildNodes | Where-Object { $_.LocalName -eq 'row' })) {
            $values = @{ A=''; B=''; C=''; D=''; E='' }
            foreach ($cell in @($rowNode.ChildNodes | Where-Object { $_.LocalName -eq 'c' })) {
                $column = [regex]::Match([string]$cell.GetAttribute('r'), '^[A-Z]+').Value
                if ($values.ContainsKey($column)) { $values[$column] = (Get-XlsxCellText $cell $sharedStrings).Trim() }
            }
            if ($values.A -like '新任务填写区*') { $taskSectionSeen = $true; continue }
            if (-not $headerFound) {
                if ((-not $hasTaskSectionMarker -or $taskSectionSeen) -and $values.A -eq '车1图片文件名' -and $values.B -eq '车2图片文件名' -and $values.C -eq '型号' -and $values.D -eq '年份' -and $values.E -eq '画板命名') { $headerFound = $true }
                continue
            }
            if ($values.A -like '提交说明*') { break }
            $allValues = @($values.A,$values.B,$values.C,$values.D,$values.E)
            if (@($allValues | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -eq 0) { continue }
            if ($values.A -match '^\d+$' -and $values.A -eq $values.B -and $values.A -eq $values.C -and $values.A -eq $values.D -and $values.A -eq $values.E) { continue }
            $rowNumber = [string]$rowNode.r
            $paths = @()
            foreach ($imageName in @($values.A,$values.B)) {
                $path = Resolve-XlsxImagePath -ImageValue $imageName -PreferredFolder $vehicleImageFolder -WorkbookPath $WorkbookPath
                $paths += $path
            }
            [void]$jobs.Add([pscustomobject]@{ Car1Image=$paths[0]; Car2Image=$paths[1]; Model=$values.C; Year=$values.D; ArtboardName=$values.E })
        }
        if (-not $headerFound) { throw '未识别到 JH车型模板标题行。需要：车1图片文件名、车2图片文件名、型号、年份、画板命名。' }
        return @($jobs)
    }
    finally { $archive.Dispose(); $fileStream.Dispose() }
}

function Read-SizeTemplateXlsxRows {
    param([string]$WorkbookPath)
    if (-not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) { throw "未找到 XLSX 信息表：$WorkbookPath" }
    $fileStream = New-Object System.IO.FileStream($WorkbookPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $archive = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    try {
        $sharedStrings = [System.Collections.Generic.List[string]]::new()
        $sharedXml = Read-OpenXmlEntry $archive 'xl/sharedStrings.xml'
        if ($null -ne $sharedXml) { foreach ($item in @($sharedXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'si' })) { [void]$sharedStrings.Add([string]$item.InnerText) } }
        $sheetXml = Read-OpenXmlEntry $archive 'xl/worksheets/sheet1.xml'
        if ($null -eq $sheetXml) { throw 'XLSX 缺少第一个工作表。' }
        $sheetData = @($sheetXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'sheetData' }) | Select-Object -First 1
        if ($null -eq $sheetData) { throw 'XLSX 中没有可读取的数据行。' }
        $hasTaskSectionMarker = Test-XlsxHasTaskSectionMarker -SheetData $sheetData -SharedStrings $sharedStrings
        $taskSectionSeen = $false; $headerFound = $false; $jobs = [System.Collections.Generic.List[object]]::new()
        foreach ($rowNode in @($sheetData.ChildNodes | Where-Object { $_.LocalName -eq 'row' })) {
            $values = @{ A=''; B=''; C=''; D=''; E='' }
            foreach ($cell in @($rowNode.ChildNodes | Where-Object { $_.LocalName -eq 'c' })) {
                $column = [regex]::Match([string]$cell.GetAttribute('r'), '^[A-Z]+').Value
                if ($values.ContainsKey($column)) { $values[$column] = (Get-XlsxCellText $cell $sharedStrings).Trim() }
            }
            if ($values.A -like '新任务填写区*') { $taskSectionSeen = $true; continue }
            if (-not $headerFound) {
                if ((-not $hasTaskSectionMarker -or $taskSectionSeen) -and $values.A -eq '标题' -and $values.B -eq '后刮1' -and $values.C -eq '前刮1' -and $values.D -eq '前刮2' -and $values.E -eq '画板命名') { $headerFound = $true }
                continue
            }
            if ($values.A -like '提交说明*' -or $values.A -like '填写完成后*') { break }
            $allValues = @($values.A,$values.B,$values.C,$values.D,$values.E)
            if (@($allValues | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -eq 0) { continue }
            if ($values.A -match '^\d+$' -and $values.A -eq $values.B -and $values.A -eq $values.C -and $values.A -eq $values.D -and $values.A -eq $values.E) { continue }
            [void]$jobs.Add([pscustomobject]@{ SizeTitle=$values.A; RearWiper1=$values.B; FrontWiper1=$values.C; FrontWiper2=$values.D; ArtboardName=$values.E })
        }
        if (-not $headerFound) { throw '未识别到尺寸图模板标题行。需要：标题、后刮1、前刮1、前刮2、画板命名。' }
        return @($jobs)
    }
    finally { $archive.Dispose(); $fileStream.Dispose() }
}

function Get-XlsxTemplateKey {
    param([string]$WorkbookPath)
    if (-not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) { throw "未找到 XLSX 信息表：$WorkbookPath" }
    $fileStream = New-Object System.IO.FileStream($WorkbookPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $archive = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    try {
        $sharedStrings = [System.Collections.Generic.List[string]]::new()
        $sharedXml = Read-OpenXmlEntry $archive 'xl/sharedStrings.xml'
        if ($null -ne $sharedXml) { foreach ($item in @($sharedXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'si' })) { [void]$sharedStrings.Add([string]$item.InnerText) } }
        $sheetXml = Read-OpenXmlEntry $archive 'xl/worksheets/sheet1.xml'
        if ($null -eq $sheetXml) { throw 'XLSX 缺少第一个工作表。' }
        $sheetData = @($sheetXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'sheetData' }) | Select-Object -First 1
        if ($null -eq $sheetData) { throw 'XLSX 中没有可读取的数据行。' }
        foreach ($rowNode in @($sheetData.ChildNodes | Where-Object { $_.LocalName -eq 'row' })) {
            $values = @{ A=''; B=''; C=''; D=''; E='' }
            foreach ($cell in @($rowNode.ChildNodes | Where-Object { $_.LocalName -eq 'c' })) {
                $column = [regex]::Match([string]$cell.GetAttribute('r'), '^[A-Z]+').Value
                if ($values.ContainsKey($column)) { $values[$column] = (Get-XlsxCellText $cell $sharedStrings).Trim() }
            }
            if ($values.A -eq '车1图片文件名' -and $values.B -eq '车2图片文件名' -and $values.C -eq '型号' -and $values.D -eq '年份' -and $values.E -eq '画板命名') { return 'vehicle' }
            if ($values.A -eq '标题' -and $values.B -eq '后刮1' -and $values.C -eq '前刮1' -and $values.D -eq '前刮2' -and $values.E -eq '画板命名') { return 'size' }
            if ($values.A -eq '图片实际文件名' -and $values.B -eq '品牌' -and $values.C -eq '型号' -and $values.D -eq '年份' -and ($values.E -eq '附加信息' -or $values.E -eq '生成画板命名')) { return 'legacy' }
        }
        throw '未识别到信息表标题行。请使用 5P普通款、JH车型模板或尺寸图模板生成的信息表。'
    }
    finally { $archive.Dispose(); $fileStream.Dispose() }
}

function Get-PackagePropertyText {
    param($Object, [string]$Name)

    if ($null -eq $Object) { return '' }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return '' }
    return ([string]$property.Value).Trim()
}

function Read-ExternalTemplatePackageManifest {
    param([string]$WorkbookPath)

    if (-not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) { throw "未找到 XLSX 信息表：$WorkbookPath" }
    $fileStream = New-Object System.IO.FileStream($WorkbookPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $archive = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    try {
        $sharedStrings = [System.Collections.Generic.List[string]]::new()
        $sharedXml = Read-OpenXmlEntry $archive 'xl/sharedStrings.xml'
        if ($null -ne $sharedXml) { foreach ($item in @($sharedXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'si' })) { [void]$sharedStrings.Add([string]$item.InnerText) } }
        $sheetXml = Read-OpenXmlEntry $archive 'xl/worksheets/sheet1.xml'
        if ($null -eq $sheetXml) { throw 'XLSX 缺少第一个工作表。' }
        $sheetData = @($sheetXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'sheetData' }) | Select-Object -First 1
        if ($null -eq $sheetData) { throw 'XLSX 中没有可读取的数据行。' }

        $manifestText = ''
        foreach ($rowNode in @($sheetData.ChildNodes | Where-Object { $_.LocalName -eq 'row' })) {
            $values = @{ A = ''; B = '' }
            foreach ($cell in @($rowNode.ChildNodes | Where-Object { $_.LocalName -eq 'c' })) {
                $column = [regex]::Match([string]$cell.GetAttribute('r'), '^[A-Z]+').Value
                if ($values.ContainsKey($column)) { $values[$column] = (Get-XlsxCellText $cell $sharedStrings).Trim() }
            }
            if ($values.A -eq '外部模板包配置') { $manifestText = $values.B; break }
        }
        if ([string]::IsNullOrWhiteSpace($manifestText)) { throw '此 XLSX 未包含“外部模板包配置”，不是可投放的新模板信息表。' }
        try { $manifest = $manifestText | ConvertFrom-Json -ErrorAction Stop }
        catch { throw '“外部模板包配置”不是有效 JSON。请重新使用 Codex 生成的新智能表格。' }

        $schema = Get-PackagePropertyText $manifest 'schema'
        if ($schema -ne 'OfflinePsTemplatePackageV1') { throw '外部模板包配置版本不受支持。需要：OfflinePsTemplatePackageV1。' }
        $packageName = Get-PackagePropertyText $manifest 'packageName'
        $templateFile = Get-PackagePropertyText $manifest 'templateFile'
        $rootGroup = Get-PackagePropertyText $manifest 'rootGroup'
        $artboardNameColumn = Get-PackagePropertyText $manifest 'artboardNameColumn'
        if ([string]::IsNullOrWhiteSpace($packageName) -or $packageName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or $packageName.Contains('\') -or $packageName.Contains('/')) { throw '外部模板包的 packageName 无效。' }
        if ([string]::IsNullOrWhiteSpace($templateFile) -or $templateFile -match '[\\/:]' -or $templateFile.Contains('..') -or [System.IO.Path]::GetExtension($templateFile).ToLowerInvariant() -notin @('.psb','.psd')) { throw '外部模板包的 templateFile 必须是模板文件名（.psb 或 .psd）。' }
        if ([string]::IsNullOrWhiteSpace($rootGroup) -or [string]::IsNullOrWhiteSpace($artboardNameColumn)) { throw '外部模板包缺少 rootGroup 或 artboardNameColumn。' }

        $widthText = Get-PackagePropertyText $manifest 'artboardWidthPx'
        $heightText = Get-PackagePropertyText $manifest 'artboardHeightPx'
        $gapText = Get-PackagePropertyText $manifest 'artboardGapPx'
        try { $width = [int]$widthText; $height = [int]$heightText; $gap = [int]$gapText }
        catch { throw '外部模板包的画板宽、高或间距不是有效数字。' }
        if ($width -lt 1 -or $height -lt 1 -or $gap -lt 0) { throw '外部模板包的画板宽、高或间距无效。' }

        $fields = @($manifest.fields)
        if ($fields.Count -lt 1 -or $fields.Count -gt 8) { throw '外部模板包只能包含 1 到 8 个替换字段。' }
        $seenKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $seenColumns = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $normalizedFields = @()
        foreach ($field in $fields) {
            $key = Get-PackagePropertyText $field 'key'
            $column = Get-PackagePropertyText $field 'column'
            $layer = Get-PackagePropertyText $field 'layer'
            $type = (Get-PackagePropertyText $field 'type').ToLowerInvariant()
            $requiredText = (Get-PackagePropertyText $field 'required').ToLowerInvariant()
            $required = -not ($requiredText -in @('false','0','no'))
            if ($key -notmatch '^[A-Za-z][A-Za-z0-9_]{0,31}$' -or -not $seenKeys.Add($key)) { throw "外部模板包字段 key 无效或重复：$key" }
            if ([string]::IsNullOrWhiteSpace($column) -or -not $seenColumns.Add($column) -or $column -eq $artboardNameColumn) { throw "外部模板包字段 column 无效或重复：$column" }
            if ([string]::IsNullOrWhiteSpace($layer) -or $type -notin @('image','text','smartobjectchoice')) { throw "外部模板包字段 $key 的 layer 或 type 无效。" }
            $optionValues = @()
            if ($type -eq 'smartobjectchoice') {
                $optionsProperty = $field.PSObject.Properties['options']
                if ($null -eq $optionsProperty -or $null -eq $optionsProperty.Value) { throw "外部模板包字段 $key 缺少 options。" }
                $seenOptions = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                foreach ($rawOption in @($optionsProperty.Value)) {
                    $optionValue = ([string]$rawOption).Trim()
                    if ([string]::IsNullOrWhiteSpace($optionValue) -or -not $seenOptions.Add($optionValue)) { throw "外部模板包字段 $key 的 options 无效或重复。" }
                    $optionValues += $optionValue
                }
                if ($optionValues.Count -lt 2) { throw "外部模板包字段 $key 至少需要两个可选项。" }
            }
            $normalizedFields += [pscustomobject]@{ Key=$key; Column=$column; Layer=$layer; Type=$type; Required=$required; Options=@($optionValues) }
        }

        $imageFolderName = Get-PackagePropertyText $manifest 'imageFolderName'
        if ([string]::IsNullOrWhiteSpace($imageFolderName)) { $imageFolderName = $packageName }
        if ($imageFolderName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or $imageFolderName.Contains('\') -or $imageFolderName.Contains('/')) { throw '外部模板包的 imageFolderName 无效。' }
        $outputPrefix = Get-PackagePropertyText $manifest 'outputPrefix'
        if ([string]::IsNullOrWhiteSpace($outputPrefix)) { $outputPrefix = $packageName }

        return [pscustomobject]@{
            Schema = $schema
            PackageName = $packageName
            TemplateFile = $templateFile
            RootGroup = $rootGroup
            ArtboardNameColumn = $artboardNameColumn
            ArtboardWidthPx = $width
            ArtboardHeightPx = $height
            ArtboardGapPx = $gap
            ImageFolderName = $imageFolderName
            OutputPrefix = $outputPrefix
            # 普通总 PSB 画板模板未声明 outputMode 时，明确归类为 artboards。
            # 这样后续双端独立 PSD 的兼容分支不会在严格模式下访问缺失属性。
            OutputMode = 'artboards'
            Fields = @($normalizedFields)
            WorkbookPath = [System.IO.Path]::GetFullPath($WorkbookPath)
        }
    }
    finally { $archive.Dispose(); $fileStream.Dispose() }
}

function Read-ExternalTemplatePackageRows {
    param([string]$WorkbookPath, $Manifest)

    $preferredImageFolder = Join-Path $externalImageFolder $Manifest.ImageFolderName
    New-Item -ItemType Directory -Path $preferredImageFolder -Force | Out-Null
    $fileStream = New-Object System.IO.FileStream($WorkbookPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $archive = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    try {
        $sharedStrings = [System.Collections.Generic.List[string]]::new()
        $sharedXml = Read-OpenXmlEntry $archive 'xl/sharedStrings.xml'
        if ($null -ne $sharedXml) { foreach ($item in @($sharedXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'si' })) { [void]$sharedStrings.Add([string]$item.InnerText) } }
        $sheetXml = Read-OpenXmlEntry $archive 'xl/worksheets/sheet1.xml'
        if ($null -eq $sheetXml) { throw 'XLSX 缺少第一个工作表。' }
        $sheetData = @($sheetXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'sheetData' }) | Select-Object -First 1
        if ($null -eq $sheetData) { throw 'XLSX 中没有可读取的数据行。' }

        $hasTaskSectionMarker = Test-XlsxHasTaskSectionMarker -SheetData $sheetData -SharedStrings $sharedStrings
        $taskSectionSeen = $false; $headerColumns = $null; $jobs = [System.Collections.Generic.List[object]]::new()
        foreach ($rowNode in @($sheetData.ChildNodes | Where-Object { $_.LocalName -eq 'row' })) {
            $rowValues = @{}
            foreach ($cell in @($rowNode.ChildNodes | Where-Object { $_.LocalName -eq 'c' })) {
                $column = [regex]::Match([string]$cell.GetAttribute('r'), '^[A-Z]+').Value
                $rowValues[$column] = (Get-XlsxCellText $cell $sharedStrings).Trim()
            }
            $firstCell = if ($rowValues.ContainsKey('A')) { [string]$rowValues.A } else { '' }
            if ($firstCell -like '新任务填写区*') { $taskSectionSeen = $true; continue }
            if ($null -eq $headerColumns) {
                if ($hasTaskSectionMarker -and -not $taskSectionSeen) { continue }
                $candidate = @{}
                foreach ($column in $rowValues.Keys) { if (-not [string]::IsNullOrWhiteSpace($rowValues[$column])) { $candidate[[string]$rowValues[$column]] = $column } }
                $allHeadersPresent = $candidate.ContainsKey($Manifest.ArtboardNameColumn)
                foreach ($field in @($Manifest.Fields)) { if (-not $candidate.ContainsKey($field.Column)) { $allHeadersPresent = $false; break } }
                if ($allHeadersPresent) { $headerColumns = $candidate }
                continue
            }
            if ($firstCell -like '提交说明*' -or $firstCell -like '填写完成后*') { break }
            $values = [ordered]@{}; $hasValue = $false
            foreach ($field in @($Manifest.Fields)) {
                $rawValue = if ($rowValues.ContainsKey($headerColumns[$field.Column])) { [string]$rowValues[$headerColumns[$field.Column]] } else { '' }
                if (-not [string]::IsNullOrWhiteSpace($rawValue)) { $hasValue = $true }
                if ($field.Type -eq 'image' -and -not [string]::IsNullOrWhiteSpace($rawValue)) {
                    $imagePath = Resolve-XlsxImagePath -ImageValue $rawValue -PreferredFolder $preferredImageFolder -WorkbookPath $WorkbookPath
                    if (-not (Test-Path -LiteralPath $imagePath -PathType Leaf)) {
                        $fallbackPath = Join-Path $imageFolder ([System.IO.Path]::GetFileName($rawValue))
                        if (Test-Path -LiteralPath $fallbackPath -PathType Leaf) { $imagePath = $fallbackPath }
                    }
                    $values[$field.Key] = $imagePath
                }
                else { $values[$field.Key] = $rawValue }
            }
            $artboardName = if ($rowValues.ContainsKey($headerColumns[$Manifest.ArtboardNameColumn])) { [string]$rowValues[$headerColumns[$Manifest.ArtboardNameColumn]] } else { '' }
            if (-not [string]::IsNullOrWhiteSpace($artboardName)) { $hasValue = $true }
            if (-not $hasValue) { continue }
            [void]$jobs.Add([pscustomobject]@{ Values=[pscustomobject]$values; ArtboardName=$artboardName })
        }
        if ($null -eq $headerColumns) { throw "未识别到外部模板包标题行。需要配置字段和 [$($Manifest.ArtboardNameColumn)] 列。" }
        return @($jobs)
    }
    finally { $archive.Dispose(); $fileStream.Dispose() }
}

function Get-XlsxTemplateKeyIncludingExternal {
    param([string]$WorkbookPath)

    try {
        [void](Read-ExternalTemplatePackageManifest -WorkbookPath $WorkbookPath)
        return 'external'
    }
    catch {
        return Get-XlsxTemplateKey -WorkbookPath $WorkbookPath
    }
}

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="离线 PSB 画板批量替换" Width="1340" Height="720" MinWidth="1080" MinHeight="600"
        WindowStartupLocation="CenterScreen" Background="#F5F7FA">
  <Grid Margin="22">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <Grid.ColumnDefinitions><ColumnDefinition/></Grid.ColumnDefinitions>
    <StackPanel Grid.Row="0">
      <TextBlock x:Name="Headline" Text="PSB 画板批量替换" FontSize="26" FontWeight="SemiBold" Foreground="#17365D"/>
      <TextBlock x:Name="Subtitle" Margin="0,5,0,14" TextWrapping="Wrap" Foreground="#475569" FontSize="13"/>
    </StackPanel>
    <Grid Grid.Row="1" Margin="0,0,0,14">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="Auto"/><ColumnDefinition Width="190"/><ColumnDefinition Width="22"/>
        <ColumnDefinition Width="Auto"/><ColumnDefinition Width="300"/><ColumnDefinition Width="*"/>
      </Grid.ColumnDefinitions>
      <TextBlock Grid.Column="0" VerticalAlignment="Center" Text="处理方式：" FontWeight="SemiBold"/>
      <ComboBox x:Name="TemplateSelector" Grid.Column="1" Height="29" SelectedIndex="0"><ComboBoxItem Content="JH车型模板"/><ComboBoxItem Content="5P普通款"/><ComboBoxItem Content="尺寸图模板"/><ComboBoxItem Content="直接选择模板 + XLSX"/><ComboBoxItem Content="5P硅胶套装白底模板"/><ComboBoxItem Content="5P硅胶款产品信息图模板"/></ComboBox>
      <TextBlock x:Name="OutputNameLabel" Grid.Column="3" VerticalAlignment="Center" Text="PSB 文件名前缀：" FontWeight="SemiBold"/>
      <TextBox x:Name="OutputName" Grid.Column="4" Height="29" Padding="7,4"/>
      <StackPanel Grid.Column="5" Grid.RowSpan="2" Margin="20,0,0,0" VerticalAlignment="Center">
        <TextBlock x:Name="LayoutHint" TextWrapping="Wrap" Foreground="#64748B"/>
        <TextBlock x:Name="ArtboardLimitHint" Margin="0,3,0,0" TextWrapping="Wrap" Foreground="#0F766E" FontSize="12"/>
        <TextBlock x:Name="WorkbookHint" Margin="0,3,0,0" TextWrapping="Wrap" Foreground="#2F75B5" FontSize="12"/>
      </StackPanel>
      <TextBlock x:Name="ArtboardsPerFileLabel" Grid.Row="1" Grid.Column="0" Margin="0,10,0,0" VerticalAlignment="Center" Text="每份文件画板数：" FontWeight="SemiBold"/>
      <ComboBox x:Name="ArtboardsPerFileSelector" Grid.Row="1" Grid.Column="1" Margin="0,10,0,0" Height="29"/>
      <TextBlock Grid.Row="1" Grid.Column="3" Grid.ColumnSpan="2" Margin="0,10,0,0" VerticalAlignment="Center" Text="选择数量仅影响本次提交；信息表中的默认规则不会被修改。" Foreground="#64748B" FontSize="12"/>
    </Grid>
    <DataGrid x:Name="QueueGrid" Grid.Row="2" AutoGenerateColumns="False" CanUserAddRows="False"
              AlternatingRowBackground="#F8FAFC" HeadersVisibility="Column" RowHeight="30"
              GridLinesVisibility="Horizontal" SelectionMode="Single" SelectionUnit="FullRow"
              Background="White" BorderBrush="#CBD5E1" BorderThickness="1">
      <DataGrid.Columns>
        <DataGridTextColumn Header="序号" Binding="{Binding Sequence}" IsReadOnly="True" Width="55"/>
        <DataGridTextColumn Header="车辆图片路径 / 文件名" Binding="{Binding VehicleImage, UpdateSourceTrigger=PropertyChanged}" Width="*" MinWidth="285"/>
        <DataGridTextColumn Header="品牌" Binding="{Binding Brand, UpdateSourceTrigger=PropertyChanged}" Width="145"/>
        <DataGridTextColumn Header="型号" Binding="{Binding Model, UpdateSourceTrigger=PropertyChanged}" Width="175"/>
        <DataGridTextColumn Header="年份" Binding="{Binding Year, UpdateSourceTrigger=PropertyChanged}" Width="125"/>
        <DataGridTextColumn Header="附加信息（可空）" Binding="{Binding AdditionalInfo, UpdateSourceTrigger=PropertyChanged}" Width="180"/>
        <DataGridTextColumn Header="图片适配" Binding="{Binding VehicleFit, UpdateSourceTrigger=PropertyChanged}" Width="90"/>
        <DataGridTextColumn Header="扩展字段 6" Binding="{Binding External6, UpdateSourceTrigger=PropertyChanged}" Width="180" Visibility="Collapsed"/>
        <DataGridTextColumn Header="扩展字段 7" Binding="{Binding External7, UpdateSourceTrigger=PropertyChanged}" Width="180" Visibility="Collapsed"/>
        <DataGridTextColumn Header="扩展字段 8" Binding="{Binding External8, UpdateSourceTrigger=PropertyChanged}" Width="180" Visibility="Collapsed"/>
      </DataGrid.Columns>
    </DataGrid>
    <Grid Grid.Row="3" Margin="0,16,0,0">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <WrapPanel Grid.Row="0" Grid.Column="0">
        <Button x:Name="PickImage" Padding="14,7" Margin="0,0,10,8" Content="为选中行选择图片"/>
        <Button x:Name="PickImage2" Padding="14,7" Margin="0,0,10,8" Content="为选中行选择车2"/>
        <Button x:Name="AddRow" Padding="14,7" Margin="0,0,10,8" Content="新增一行"/>
        <Button x:Name="RemoveRow" Padding="14,7" Margin="0,0,10,8" Content="删除选中行"/>
        <Button x:Name="ImportImages" Padding="14,7" Margin="0,0,10,8" Content="导入替换图全部"/>
        <Button x:Name="SelectDirectTemplate" Padding="14,7" Margin="0,0,10,8" Content="选择 PSD/PSB 模板"/>
        <Button x:Name="SelectXlsx" Padding="14,7" Margin="0,0,10,8" Content="选择 XLSX 信息表"/>
        <Button x:Name="ImportXlsx" Padding="14,7" Margin="0,0,10,8" Content="导入 XLSX 信息"/>
        <Button x:Name="ManageAssets" Padding="14,7" Margin="0,0,10,8" Background="#334155" Foreground="White" Content="素材与文件管理"/>
        <Button x:Name="OpenInfo" Padding="14,7" Margin="0,0,10,8" Content="打开 XLSX 信息表"/>
        <Button x:Name="OpenFolder" Padding="14,7" Margin="0,0,10,8" Content="打开图片文件夹"/>
        <Button x:Name="RandomTest" Padding="14,7" Margin="0,0,10,8" Content="填充随机测试文字"/>
      </WrapPanel>
      <Button x:Name="Generate" Grid.Row="0" Grid.Column="1" Padding="22,7" Background="#17365D" Foreground="White" FontWeight="SemiBold" Content="生成 PSB 源文件"/>
      <Border x:Name="RunMonitorPanel" Grid.Row="1" Grid.ColumnSpan="2" Visibility="Collapsed" Margin="0,6,0,0" Padding="10,8" BorderBrush="#BFDBFE" BorderThickness="1" Background="#EFF6FF" CornerRadius="4">
        <Grid>
          <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
          <TextBlock x:Name="RunStatusText" Grid.Column="0" VerticalAlignment="Center" TextWrapping="Wrap" Foreground="#17365D" FontWeight="SemiBold" Text="任务已启动，正在等待 Photoshop。"/>
          <Button x:Name="PauseRun" Grid.Column="1" Margin="14,0,8,0" Padding="14,6" Background="#A16207" Foreground="White" Content="暂停生成（当前画板完成后）"/>
          <Button x:Name="ResumeRun" Grid.Column="2" Padding="14,6" Background="#166534" Foreground="White" Visibility="Collapsed" Content="继续生成"/>
        </Grid>
      </Border>
    </Grid>
  </Grid>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)
if (Test-Path -LiteralPath $appIconPath -PathType Leaf) {
    $window.Icon = [System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.Uri([System.IO.Path]::GetFullPath($appIconPath))))
}
foreach ($name in @('Headline','Subtitle','LayoutHint','ArtboardLimitHint','WorkbookHint','TemplateSelector','OutputNameLabel','OutputName','ArtboardsPerFileLabel','ArtboardsPerFileSelector','QueueGrid','PickImage','PickImage2','AddRow','RemoveRow','ImportImages','SelectDirectTemplate','SelectXlsx','ImportXlsx','ManageAssets','OpenInfo','OpenFolder','RandomTest','Generate','RunMonitorPanel','RunStatusText','PauseRun','ResumeRun')) { Set-Variable -Name $name -Value $window.FindName($name) }
$queue = [System.Collections.ObjectModel.ObservableCollection[object]]::new(); $QueueGrid.ItemsSource = $queue
$script:selectedInfoWorkbook = ''
$script:externalPackage = $null
$script:runProgressPath = ''
$script:runControlPath = ''
$script:runnerProcess = $null
$script:runProgressTimer = $null

function Get-RunProgressState {
    $state = @{}
    if ([string]::IsNullOrWhiteSpace($script:runProgressPath) -or -not (Test-Path -LiteralPath $script:runProgressPath -PathType Leaf)) { return $state }
    try {
        foreach ($line in @(Get-Content -LiteralPath $script:runProgressPath -Encoding UTF8 -ErrorAction Stop)) {
            $separator = $line.IndexOf('=')
            if ($separator -gt 0) { $state[$line.Substring(0, $separator)] = $line.Substring($separator + 1) }
        }
    }
    catch { }
    return $state
}

function Set-RunPauseState {
    param([bool]$Paused)
    if ([string]::IsNullOrWhiteSpace($script:runControlPath)) { return }
    try {
        [System.IO.File]::WriteAllText($script:runControlPath, ('paused=' + $Paused.ToString().ToLowerInvariant() + "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    }
    catch { [System.Windows.MessageBox]::Show("无法更新暂停状态：$($_.Exception.Message)",'操作失败','OK','Warning') }
}

function Update-RunMonitor {
    $state = Get-RunProgressState
    $status = [string]$state['status']; $stage = [string]$state['stage']; $current = [string]$state['current']; $total = [string]$state['total']
    $fileName = [string]$state['fileName']; $fileRange = [string]$state['fileRange']; $artboardName = [string]$state['artboardName']
    $fileLabel = if ([string]::IsNullOrWhiteSpace($fileRange)) { $fileName } else { $fileRange }
    if ([string]::IsNullOrWhiteSpace($status)) {
        $RunStatusText.Text = '任务已启动，正在等待 Photoshop 连接。'
    } elseif ($status -eq '正在生成画板' -or $status -eq '已完成画板' -or $status -eq '继续生成') {
        $verb = if ($status -eq '已完成画板') { '已完成' } elseif ($status -eq '继续生成') { '已继续生成，正在处理' } else { '正在生成' }
        $RunStatusText.Text = ('{0}：{1} 第 {2}/{3} 个画板  {4}' -f $fileLabel, $verb, $current, $total, $artboardName)
    } elseif ($status -eq '已暂停') {
        $RunStatusText.Text = ('{0}：已安全暂停在第 {1}/{2} 个画板；点击“继续生成”后再处理此画板。' -f $fileLabel, $current, $total)
        $PauseRun.Visibility = 'Collapsed'; $ResumeRun.Visibility = 'Visible'
    } elseif ($status -eq '已保存' -or $status -eq '全部完成') {
        $RunStatusText.Text = if ($status -eq '已保存') { $fileLabel + '：已保存，正在继续下一份文件。' } else { '全部文件已保存完成。' }
        $PauseRun.Visibility = 'Collapsed'; $ResumeRun.Visibility = 'Collapsed'; $Generate.IsEnabled = $true
        if ($null -ne $script:runProgressTimer) { $script:runProgressTimer.Stop() }
    } elseif ($status -eq '失败') {
        $RunStatusText.Text = '任务未完成：' + $stage
        $PauseRun.Visibility = 'Collapsed'; $ResumeRun.Visibility = 'Collapsed'; $Generate.IsEnabled = $true
        if ($null -ne $script:runProgressTimer) { $script:runProgressTimer.Stop() }
    } else {
        $RunStatusText.Text = if ([string]::IsNullOrWhiteSpace($stage)) { '任务状态：' + $status } else { '任务状态：' + $stage }
    }
}

function Start-RunMonitor {
    param([string]$ProgressPath, [string]$ControlPath, $RunnerProcess)
    $script:runProgressPath = $ProgressPath; $script:runControlPath = $ControlPath; $script:runnerProcess = $RunnerProcess
    $RunMonitorPanel.Visibility = 'Visible'; $RunStatusText.Text = '任务已启动，正在等待 Photoshop 连接。'
    $Generate.IsEnabled = $false; $PauseRun.Visibility = 'Visible'; $PauseRun.IsEnabled = $true; $ResumeRun.Visibility = 'Collapsed'
    if ($null -eq $script:runProgressTimer) {
        $script:runProgressTimer = New-Object System.Windows.Threading.DispatcherTimer
        $script:runProgressTimer.Interval = [TimeSpan]::FromMilliseconds(350)
        $script:runProgressTimer.Add_Tick({ Update-RunMonitor })
    }
    $script:runProgressTimer.Start()
    Update-RunMonitor
}

function Set-ArtboardsPerFileOptions {
    param([int]$Columns = 5, [int]$DefaultPerFile = 20, [bool]$Visible = $true)
    if ($Columns -lt 1 -or $Columns -gt 10) { throw "每行画板数无效：$Columns" }
    if ($DefaultPerFile -lt 1 -or $DefaultPerFile -gt 60 -or ($DefaultPerFile % $Columns) -ne 0) { throw "模板默认每份画板数无效：$DefaultPerFile" }
    $script:isUpdatingArtboardsPerFileSelector = $true
    try {
        $ArtboardsPerFileSelector.Items.Clear()
        $defaultItem = New-Object System.Windows.Controls.ComboBoxItem
        $defaultItem.Content = '按信息表默认（' + $DefaultPerFile + '）'
        $defaultItem.Tag = '0'
        [void]$ArtboardsPerFileSelector.Items.Add($defaultItem)
        for ($value = $Columns; $value -le 60; $value += $Columns) {
            $item = New-Object System.Windows.Controls.ComboBoxItem
            $item.Content = $value.ToString() + ' 个画板'
            $item.Tag = $value.ToString()
            [void]$ArtboardsPerFileSelector.Items.Add($item)
        }
        $ArtboardsPerFileSelector.SelectedIndex = 0
    }
    finally {
        $script:isUpdatingArtboardsPerFileSelector = $false
    }
    $ArtboardsPerFileSelector.Visibility = if ($Visible) { 'Visible' } else { 'Collapsed' }
    $ArtboardsPerFileSelector.IsEnabled = $Visible
    $ArtboardsPerFileLabel.Visibility = if ($Visible) { 'Visible' } else { 'Collapsed' }
}

function Get-SelectedArtboardsPerFile {
    param([int]$Columns = 5, [int]$DefaultPerFile = 20)
    $selectedValue = 0
    if ($null -ne $ArtboardsPerFileSelector.SelectedItem -and $null -ne $ArtboardsPerFileSelector.SelectedItem.Tag) {
        try { $selectedValue = [int]([string]$ArtboardsPerFileSelector.SelectedItem.Tag) }
        catch { throw '每份文件画板数选择无效。' }
    }
    $result = if ($selectedValue -gt 0) { $selectedValue } else { $DefaultPerFile }
    if ($result -lt 1 -or $result -gt 60) { throw "每份文件画板数必须为 1 到 60：$result" }
    if (($result % $Columns) -ne 0) { throw "每份文件画板数 $result 必须能被每行 $Columns 个画板整除。" }
    return $result
}

function Update-ArtboardsPerFileHint {
    $columns = 5; $defaultPerFile = 20; $visible = $true
    if ($script:activeTemplateKey -eq 'external' -and $null -ne $script:externalPackage) {
        if ($script:externalPackage.OutputMode -eq 'individualpsd') { $visible = $false }
        else {
            $columns = [int]$script:externalPackage.ArtboardColumns
            $defaultPerFile = [int]$script:externalPackage.ArtboardsPerFile
        }
    }
    if (-not $visible) { $ArtboardLimitHint.Text = '独立 PSD 模式：每条记录单独保存，不建立画板。'; return }
    $perFile = Get-SelectedArtboardsPerFile -Columns $columns -DefaultPerFile $defaultPerFile
    $selectionTag = ''
    if ($null -ne $ArtboardsPerFileSelector.SelectedItem -and $null -ne $ArtboardsPerFileSelector.SelectedItem.Tag) { $selectionTag = [string]$ArtboardsPerFileSelector.SelectedItem.Tag }
    $source = if ($perFile -eq $defaultPerFile -and $selectionTag -eq '0') { '信息表默认' } else { '本次选择' }
    $ArtboardLimitHint.Text = '当前：每行 ' + $columns + ' 个画板；每份 PSB ' + $perFile + ' 个画板（' + $source + '）。'
}

function Set-GridColumn { param([int]$Index,[string]$Header,[string]$Path,[bool]$Visible=$true)
    $column = $QueueGrid.Columns[$Index]; $column.Header = $Header; $column.Visibility = if ($Visible) { 'Visible' } else { 'Collapsed' }
    $binding = New-Object System.Windows.Data.Binding($Path); $binding.UpdateSourceTrigger = [System.Windows.Data.UpdateSourceTrigger]::PropertyChanged; $column.Binding = $binding
}
function Test-DirectTemplateCompatibility {
    param([string]$Path, $Package)
    if ($null -eq $Package -or $Package.OutputMode -eq 'individualpsd') { return }
    $actual = [System.IO.Path]::GetFileName($Path)
    if (-not [string]::Equals($actual, $Package.TemplateFile, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "所选模板文件名 [$actual] 与 XLSX 要求的模板文件 [$($Package.TemplateFile)] 不一致。请选对应 PSD/PSB。"
    }
}
function Set-DirectTemplatePath {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "未找到模板文件：$Path" }
    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -notin @('.psd','.psb')) { throw '模板必须是 PSD 或 PSB 文件。' }
    $resolved = [System.IO.Path]::GetFullPath($Path)
    # PSD and XLSX are independent selections. If an XLSX was already chosen,
    # keep it only when the newly selected PSD is the template it declares.
    if ($null -ne $script:externalPackage) {
        Test-DirectTemplateCompatibility -Path $resolved -Package $script:externalPackage
    }
    $script:selectedDirectTemplatePath = $resolved
    Save-AppPathSettings
}
function Get-ExternalTemplatePath {
    if (-not [string]::IsNullOrWhiteSpace($script:selectedDirectTemplatePath) -and (Test-Path -LiteralPath $script:selectedDirectTemplatePath -PathType Leaf)) { return $script:selectedDirectTemplatePath }
    if ($null -eq $script:externalPackage) { return '' }
    # The upgraded built-in 5P information table keeps using its original
    # 01_模板 PSB.  It does not require the user to copy that PSB into the
    # external-package folder merely because it now has extended fields.
    if ($script:externalPackage.TemplateFile -ieq [System.IO.Path]::GetFileName($templatePath) -and (Test-Path -LiteralPath $templatePath -PathType Leaf)) { return $templatePath }
    return (Join-Path $externalTemplateFolder $script:externalPackage.TemplateFile)
}
function Get-ExternalImageFolder {
    if ($null -eq $script:externalPackage) { return $externalImageFolder }
    $path = Join-Path $externalImageFolder $script:externalPackage.ImageFolderName
    New-Item -ItemType Directory -Path $path -Force | Out-Null
    return $path
}
function Get-ExternalFieldProperty { param([int]$Index) return ('External' + ($Index + 1)) }
function Get-ActiveImageFolder { if ($script:activeTemplateKey -eq 'vehicle') { return $vehicleImageFolder }; if ($script:activeTemplateKey -eq 'external') { return Get-ExternalImageFolder }; return $imageFolder }
function Get-DefaultWorkbook { if ($script:activeTemplateKey -eq 'vehicle') { return $vehicleInfoWorkbook }; if ($script:activeTemplateKey -eq 'size') { return $sizeInfoWorkbook }; if ($script:activeTemplateKey -eq 'external') { return '' }; return $infoWorkbook }
function Get-ActiveWorkbook { if (-not [string]::IsNullOrWhiteSpace($script:selectedInfoWorkbook)) { return $script:selectedInfoWorkbook }; return Get-DefaultWorkbook }
function Set-WorkbookHint {
    $book = Get-ActiveWorkbook
    if ($script:activeTemplateKey -eq 'external' -and [string]::IsNullOrWhiteSpace($book)) { [void]($WorkbookHint.Text = '请先点击“选择 PSD/PSB 模板”，再点击“选择 XLSX 信息表”。文件无需移动或复制。'); return }
    $prefix = if ([string]::IsNullOrWhiteSpace($script:selectedInfoWorkbook)) { '默认信息表：' } else { '已选择信息表：' }
    [void]($WorkbookHint.Text = $prefix + [System.IO.Path]::GetFileName($book))
}
function Set-ExternalGridColumns {
    # With StrictMode enabled, an empty pipeline result becomes $null rather
    # than an array. Always create a concrete array so selecting the external
    # template package before selecting its XLSX does not dereference .Count.
    $fields = @()
    if ($null -ne $script:externalPackage -and $null -ne $script:externalPackage.Fields) {
        $fields = @($script:externalPackage.Fields)
    }
    for ($index = 0; $index -lt 8; $index++) {
        if ($index -lt $fields.Count) { Set-GridColumn ($index + 1) $fields[$index].Column (Get-ExternalFieldProperty $index) $true }
        else { Set-GridColumn ($index + 1) '' '' $false }
    }
    Set-GridColumn 9 '画板命名' 'ArtboardName' $true
}
function Set-ActiveTemplateMode {
    param([switch]$PreserveExternalPackage)

    $script:activeTemplateKey = if ($TemplateSelector.SelectedIndex -eq 0) { 'vehicle' } elseif ($TemplateSelector.SelectedIndex -eq 1) { 'legacy' } elseif ($TemplateSelector.SelectedIndex -eq 2) { 'size' } else { 'external' }
    $keepBuiltin5pPackage = $false
    # “5P普通款” historically used a fixed five-field workflow.  Its current
    # workbook may now contain an extended manifest while retaining every
    # original data column and row.  Detect that exact built-in workbook so
    # selecting the ordinary 5P entry still opens the correct extended UI.
    if ($TemplateSelector.SelectedIndex -eq 1 -and -not $PreserveExternalPackage -and (Test-Path -LiteralPath $infoWorkbook -PathType Leaf)) {
        try {
            $builtinPackage = Update-ExternalTemplateCompatibilityOverrides -Package (Read-ExternalTemplatePackageManifest -WorkbookPath $infoWorkbook)
            if ($builtinPackage.TemplateFile -ieq [System.IO.Path]::GetFileName($templatePath)) {
                $script:activeTemplateKey = 'external'
                $script:externalPackage = $builtinPackage
                $script:selectedInfoWorkbook = [System.IO.Path]::GetFullPath($infoWorkbook)
                # A previously chosen direct template can belong to another
                # package.  Selecting the fixed 5P entry must always return
                # to its own original PSB rather than reuse that stale path.
                $script:selectedDirectTemplatePath = ''
                $keepBuiltin5pPackage = $true
            }
        }
        catch {
            # No embedded package means this is a legacy 5P information table;
            # retain the previous fixed-field workflow without showing noise.
        }
    }
    if (-not $PreserveExternalPackage -and -not $keepBuiltin5pPackage) { $script:selectedInfoWorkbook = '' }
    if ($script:activeTemplateKey -ne 'external') { $script:externalPackage = $null }
    elseif (-not $PreserveExternalPackage -and -not $keepBuiltin5pPackage) { $script:externalPackage = $null }
    $queue.Clear()
    if ($script:activeTemplateKey -eq 'vehicle') {
        Set-GridColumn 0 '序号' 'Sequence'; Set-GridColumn 1 '车1 图片路径 / 文件名' 'Car1Image'; Set-GridColumn 2 '车2 图片路径 / 文件名' 'Car2Image'; Set-GridColumn 3 '型号' 'Model'; Set-GridColumn 4 '年份' 'Year'; Set-GridColumn 5 '画板命名' 'ArtboardName'; Set-GridColumn 6 '' '' $false; Set-GridColumn 7 '' '' $false; Set-GridColumn 8 '' '' $false
        $Headline.Text='JH车型模板 · 双图画板批量替换'; $Subtitle.Text='替换层：车1、车2；文字层：型号、年份。两张 PNG 会替换智能对象内容，保留原有位置、缩放和图层性质。'; $LayoutHint.Text='画板名称严格使用“画板命名”；每 5 个横向排列，20 个画板生成一份 PSB。'; $OutputName.Text='JH车型模板总源文件_'+(Get-Date -Format 'yyyyMMdd-HHmm'); $PickImage.Content='为选中行选择车1'; $PickImage.Visibility='Visible'; $PickImage2.Visibility='Visible'; $ImportImages.Visibility='Collapsed'; $OpenFolder.Visibility='Visible'
    } elseif ($script:activeTemplateKey -eq 'size') {
        Set-GridColumn 0 '序号' 'Sequence'; Set-GridColumn 1 '标题' 'SizeTitle'; Set-GridColumn 2 '后刮1' 'RearWiper1'; Set-GridColumn 3 '前刮1' 'FrontWiper1'; Set-GridColumn 4 '前刮2' 'FrontWiper2'; Set-GridColumn 5 '画板命名' 'ArtboardName'; Set-GridColumn 6 '' '' $false; Set-GridColumn 7 '' '' $false; Set-GridColumn 8 '' '' $false
        $Headline.Text='尺寸图模板 · 文字画板批量替换'; $Subtitle.Text='仅替换文字层：标题、后刮1、前刮1、前刮2；保持原字体、原位置和图层性质。'; $LayoutHint.Text='画板名称严格使用“画板命名”；每 5 个横向排列，20 个画板生成一份 PSB。'; $OutputName.Text='尺寸图模板总源文件_'+(Get-Date -Format 'yyyyMMdd-HHmm'); $PickImage.Visibility='Collapsed'; $PickImage2.Visibility='Collapsed'; $ImportImages.Visibility='Collapsed'; $OpenFolder.Visibility='Collapsed'
    } elseif ($script:activeTemplateKey -eq 'legacy') {
        Set-GridColumn 0 '序号' 'Sequence'; Set-GridColumn 1 '车辆图片路径 / 文件名' 'VehicleImage'; Set-GridColumn 2 '品牌' 'Brand'; Set-GridColumn 3 '型号' 'Model'; Set-GridColumn 4 '年份' 'Year'; Set-GridColumn 5 '附加信息（可空）' 'AdditionalInfo'; Set-GridColumn 6 '图片适配' 'VehicleFit'; Set-GridColumn 7 '' '' $false; Set-GridColumn 8 '' '' $false
        $Headline.Text='5P普通款 · PSB 画板批量替换'; $Subtitle.Text='保留原有流程：替换车图、品牌、型号、年份和附加信息；附加信息留空会清空该文字。'; $LayoutHint.Text='画板按“序号_品牌_型号_年份”自动命名；每 5 个横向排列，20 个画板生成一份 PSB。'; $OutputName.Text='5P普通款总源文件_'+(Get-Date -Format 'yyyyMMdd-HHmm'); $PickImage.Content='为选中行选择图片'; $PickImage.Visibility='Visible'; $PickImage2.Visibility='Collapsed'; $ImportImages.Visibility='Visible'; $OpenFolder.Visibility='Visible'
    } else {
        Set-GridColumn 0 '序号' 'Sequence'; Set-ExternalGridColumns
        if ($null -eq $script:externalPackage) {
            $Headline.Text='直接选择模板 · 等待选择文件'; $Subtitle.Text='先选择 PSD/PSB 模板，再选择对应 XLSX 信息表。图层映射、替换字段和画板尺寸会从 XLSX 自动读取；文件无需移动或复制。'; $LayoutHint.Text='每 5 个横向排列，20 个画板生成一份 PSB。'; $OutputName.Text='批量模板总源文件_'+(Get-Date -Format 'yyyyMMdd-HHmm'); $PickImage.Visibility='Collapsed'; $PickImage2.Visibility='Collapsed'; $ImportImages.Visibility='Collapsed'; $OpenFolder.Visibility='Visible'; $RandomTest.Visibility='Collapsed'
        } else {
            $Headline.Text=$script:externalPackage.PackageName+' · 直接模板批量替换'; $Subtitle.Text='替换字段和图层映射来自已选择 XLSX。图片字段仅接受 PNG 并保持智能对象图层性质；文字字段保持原字体与位置。'; $LayoutHint.Text='画板名称严格使用 XLSX 的“'+$script:externalPackage.ArtboardNameColumn+'”；每 5 个横向排列，20 个画板生成一份 PSB。'; $OutputName.Text=$script:externalPackage.OutputPrefix+'总源文件_'+(Get-Date -Format 'yyyyMMdd-HHmm'); $PickImage.Content='为选中行选择图片'; $PickImage.Visibility='Visible'; $PickImage2.Visibility='Collapsed'; $ImportImages.Visibility='Collapsed'; $OpenFolder.Visibility='Visible'; $RandomTest.Visibility='Collapsed'
        }
    }
    [void](Set-WorkbookHint)
    [void]$QueueGrid.Items.Refresh()
}

function Get-ActiveTemplatePath {
    if ($script:activeTemplateKey -eq 'vehicle') { return $vehicleTemplatePath }
    if ($script:activeTemplateKey -eq 'size') { return $sizeTemplatePath }
    if ($script:activeTemplateKey -eq 'external') { return Get-ExternalTemplatePath }
    return $templatePath
}

function Get-DirectTemplatePickerFolder {
    if ($TemplateSelector.SelectedIndex -in @(4, 5) -and (Test-Path -LiteralPath $siliconeTemplateSourceFolder -PathType Container)) {
        return $siliconeTemplateSourceFolder
    }
    return $templateFolder
}

function Set-ActiveTemplatePath {
    param([string]$Path)

    if ($script:activeTemplateKey -eq 'external') { Set-DirectTemplatePath -Path $Path; return }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "未找到模板文件：$Path" }
    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -notin @('.psd','.psb')) { throw '模板必须是 PSD 或 PSB 文件。' }
    $resolved = [System.IO.Path]::GetFullPath($Path)
    if ($script:activeTemplateKey -eq 'vehicle') { $script:vehicleTemplatePath = $resolved }
    elseif ($script:activeTemplateKey -eq 'size') { $script:sizeTemplatePath = $resolved }
    else { $script:templatePath = $resolved }
    Save-AppPathSettings
}

function Set-ActiveImageFolder {
    param([string]$Path)

    if ($script:activeTemplateKey -eq 'external') { throw '外部投放模板包的图片目录由 XLSX 配置中的图片文件夹名称决定，请使用“外部模板包目录”。' }
    $resolved = [System.IO.Path]::GetFullPath($Path)
    New-Item -ItemType Directory -Path $resolved -Force | Out-Null
    if ($script:activeTemplateKey -eq 'vehicle') { $script:vehicleImageFolder = $resolved }
    else { $script:imageFolder = $resolved }
    Save-AppPathSettings
}

function Set-OutputFolder {
    param([string]$Path)

    $resolved = [System.IO.Path]::GetFullPath($Path)
    New-Item -ItemType Directory -Path $resolved -Force | Out-Null
    $script:outputFolder = $resolved
    Save-AppPathSettings
}

function Apply-WorkbookSelection {
    param([string]$WorkbookPath)

    if (-not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) { throw "未找到 XLSX 信息表：$WorkbookPath" }
    $resolved = [System.IO.Path]::GetFullPath($WorkbookPath)
    $detectedTemplateKey = Get-XlsxTemplateKeyIncludingExternal -WorkbookPath $resolved
    $targetIndex = if ($detectedTemplateKey -eq 'vehicle') { 0 } elseif ($detectedTemplateKey -eq 'legacy') { 1 } elseif ($detectedTemplateKey -eq 'size') { 2 } elseif ($TemplateSelector.SelectedIndex -ge 4) { $TemplateSelector.SelectedIndex } else { 3 }
    if ($detectedTemplateKey -eq 'external') {
        $package = Update-ExternalTemplateCompatibilityOverrides -Package (Read-ExternalTemplatePackageManifest -WorkbookPath $resolved)
        if ($package.TemplateFile -ieq [System.IO.Path]::GetFileName($templatePath)) {
            # This built-in table deliberately shares the original 5P PSB.
            # Do not let a saved direct-template path from an unrelated
            # package prevent the user from choosing/importing it.
            $script:selectedDirectTemplatePath = ''
        }
        elseif (-not [string]::IsNullOrWhiteSpace($script:selectedDirectTemplatePath)) { Test-DirectTemplateCompatibility -Path $script:selectedDirectTemplatePath -Package $package }
        if ($TemplateSelector.SelectedIndex -ne $targetIndex) { $TemplateSelector.SelectedIndex = $targetIndex }
        $script:externalPackage = $package
        $script:selectedInfoWorkbook = $resolved
        [void](Set-ActiveTemplateMode -PreserveExternalPackage)
    }
    else {
        if ($TemplateSelector.SelectedIndex -ne $targetIndex) { $TemplateSelector.SelectedIndex = $targetIndex }
        $script:selectedInfoWorkbook = $resolved
        if ($detectedTemplateKey -eq 'vehicle') { $script:vehicleInfoWorkbook = $resolved }
        elseif ($detectedTemplateKey -eq 'size') { $script:sizeInfoWorkbook = $resolved }
        else { $script:infoWorkbook = $resolved }
        Save-AppPathSettings
        [void](Set-WorkbookHint)
    }
}

function Select-AppFolder {
    param([string]$Title, [string]$InitialPath)

    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = $Title
    $dialog.ShowNewFolderButton = $true
    if (-not [string]::IsNullOrWhiteSpace($InitialPath) -and (Test-Path -LiteralPath $InitialPath -PathType Container)) { $dialog.SelectedPath = $InitialPath }
    try {
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dialog.SelectedPath }
        return ''
    }
    finally { $dialog.Dispose() }
}

function Show-AssetManager {
    [xml]$managerXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="素材与文件管理" Width="1020" Height="505" MinWidth="860" MinHeight="460" WindowStartupLocation="CenterOwner" Background="#F5F7FA" ResizeMode="CanResize">
  <Grid Margin="22">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>
    <Grid.ColumnDefinitions><ColumnDefinition Width="124"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
    <TextBlock Grid.Row="0" Grid.ColumnSpan="4" Text="素材与文件管理" FontSize="23" FontWeight="SemiBold" Foreground="#17365D"/>
    <TextBlock x:Name="ManagerHelp" Grid.Row="1" Grid.ColumnSpan="4" Margin="0,6,0,16" TextWrapping="Wrap" Foreground="#64748B" Text="这里的选择会保存为本机 App 设置；模板、XLSX、图片和输出位置可在以后启动时继续使用。"/>
    <TextBlock Grid.Row="2" Grid.Column="0" VerticalAlignment="Center" FontWeight="SemiBold" Text="当前模板"/>
    <TextBox x:Name="TemplatePathBox" Grid.Row="2" Grid.Column="1" Height="30" Margin="0,0,10,10" IsReadOnly="True" Background="White" VerticalContentAlignment="Center"/>
    <Button x:Name="ChooseTemplate" Grid.Row="2" Grid.Column="2" Padding="14,6" Margin="0,0,8,10" Content="选择模板"/>
    <Button x:Name="OpenTemplate" Grid.Row="2" Grid.Column="3" Padding="14,6" Margin="0,0,0,10" Content="打开位置"/>
    <TextBlock Grid.Row="3" Grid.Column="0" VerticalAlignment="Center" FontWeight="SemiBold" Text="当前 XLSX 信息表"/>
    <TextBox x:Name="WorkbookPathBox" Grid.Row="3" Grid.Column="1" Height="30" Margin="0,0,10,10" IsReadOnly="True" Background="White" VerticalContentAlignment="Center"/>
    <Button x:Name="ChooseWorkbook" Grid.Row="3" Grid.Column="2" Padding="14,6" Margin="0,0,8,10" Content="选择 XLSX"/>
    <Button x:Name="OpenWorkbook" Grid.Row="3" Grid.Column="3" Padding="14,6" Margin="0,0,0,10" Content="打开文件"/>
    <TextBlock Grid.Row="4" Grid.Column="0" VerticalAlignment="Center" FontWeight="SemiBold" Text="当前图片目录"/>
    <TextBox x:Name="ImageFolderBox" Grid.Row="4" Grid.Column="1" Height="30" Margin="0,0,10,10" IsReadOnly="True" Background="White" VerticalContentAlignment="Center"/>
    <Button x:Name="ChooseImageFolder" Grid.Row="4" Grid.Column="2" Padding="14,6" Margin="0,0,8,10" Content="选择目录"/>
    <Button x:Name="OpenImageFolder" Grid.Row="4" Grid.Column="3" Padding="14,6" Margin="0,0,0,10" Content="打开目录"/>
    <TextBlock Grid.Row="5" Grid.Column="0" VerticalAlignment="Top" Margin="0,8,0,0" FontWeight="SemiBold" Text="输出 / 外部包"/>
    <StackPanel Grid.Row="5" Grid.Column="1" Grid.ColumnSpan="3">
      <Grid Margin="0,0,0,10"><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><TextBox x:Name="OutputFolderBox" Grid.Column="0" Height="30" Margin="0,0,10,0" IsReadOnly="True" Background="White" VerticalContentAlignment="Center"/><Button x:Name="ChooseOutputFolder" Grid.Column="1" Padding="14,6" Margin="0,0,8,0" Content="更改输出位置"/><Button x:Name="OpenOutputFolder" Grid.Column="2" Padding="14,6" Content="打开"/></Grid>
      <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><TextBox x:Name="ExternalRootBox" Grid.Column="0" Height="30" Margin="0,0,10,0" IsReadOnly="True" Background="White" VerticalContentAlignment="Center"/><Button x:Name="ChooseExternalRoot" Grid.Column="1" Padding="14,6" Margin="0,0,8,0" Content="更改外部模板包目录"/><Button x:Name="OpenExternalRoot" Grid.Column="2" Padding="14,6" Content="打开"/></Grid>
    </StackPanel>
    <StackPanel Grid.Row="6" Grid.ColumnSpan="4" Margin="0,18,0,0" Orientation="Horizontal" HorizontalAlignment="Right"><Button x:Name="CloseManager" Padding="22,7" Background="#17365D" Foreground="White" Content="完成"/></StackPanel>
  </Grid>
</Window>
'@
    $reader = New-Object System.Xml.XmlNodeReader $managerXaml
    $dialogWindow = [Windows.Markup.XamlReader]::Load($reader)
    $dialogWindow.Owner = $window
    if (Test-Path -LiteralPath $appIconPath -PathType Leaf) { $dialogWindow.Icon = [System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.Uri([System.IO.Path]::GetFullPath($appIconPath)))) }
    foreach ($name in @('ManagerHelp','TemplatePathBox','WorkbookPathBox','ImageFolderBox','OutputFolderBox','ExternalRootBox','ChooseTemplate','OpenTemplate','ChooseWorkbook','OpenWorkbook','ChooseImageFolder','OpenImageFolder','ChooseOutputFolder','OpenOutputFolder','ChooseExternalRoot','OpenExternalRoot','CloseManager')) { Set-Variable -Name $name -Value $dialogWindow.FindName($name) }
    $refresh = {
        $TemplatePathBox.Text = Get-ActiveTemplatePath
        $WorkbookPathBox.Text = Get-ActiveWorkbook
        $ImageFolderBox.Text = Get-ActiveImageFolder
        $OutputFolderBox.Text = $outputFolder
        $ExternalRootBox.Text = $externalPackageRoot
        $ManagerHelp.Text = if ($script:activeTemplateKey -eq 'external') { '外部模板包的 PSD/PSB、XLSX 和 PNG 均由 XLSX 内置配置与“外部模板包目录”共同决定。选择 XLSX 后会自动识别。' } else { '当前为“' + $TemplateSelector.SelectedItem.Content + '”。这里的选择会保存为本机 App 设置；下次启动将继续使用。' }
    }
    $ChooseTemplate.Add_Click({
        try {
            if ($script:activeTemplateKey -eq 'external') { [System.Windows.MessageBox]::Show('外部投放模板包的模板文件名来自 XLSX 内置配置。请使用下方“外部模板包目录”放置或更改整个模板包。','提示','OK','Information'); return }
            $picker = New-Object Microsoft.Win32.OpenFileDialog
            $current = Get-ActiveTemplatePath
            $picker.InitialDirectory = if (Test-Path -LiteralPath (Split-Path -Parent $current) -PathType Container) { Split-Path -Parent $current } else { $templateFolder }
            $picker.Filter = 'Photoshop 模板|*.psb;*.psd'
            $picker.Title = '选择当前模板 PSD 或 PSB'
            if ($picker.ShowDialog() -eq $true) { Set-ActiveTemplatePath -Path $picker.FileName; & $refresh }
        }
        catch { [System.Windows.MessageBox]::Show("无法更改模板：$($_.Exception.Message)",'更改失败','OK','Warning') }
    })
    $OpenTemplate.Add_Click({ $path = Get-ActiveTemplatePath; $target = if (Test-Path -LiteralPath $path -PathType Leaf) { Split-Path -Parent $path } else { $path }; if (Test-Path -LiteralPath $target) { Start-Process -FilePath explorer.exe -ArgumentList $target } })
    $ChooseWorkbook.Add_Click({
        try {
            $picker = New-Object Microsoft.Win32.OpenFileDialog
            $current = Get-ActiveWorkbook
            $picker.InitialDirectory = if (-not [string]::IsNullOrWhiteSpace($current) -and (Test-Path -LiteralPath (Split-Path -Parent $current) -PathType Container)) { Split-Path -Parent $current } elseif ($script:activeTemplateKey -eq 'external') { $externalInfoFolder } else { $infoFolder }
            $picker.Filter = 'Excel 信息表|*.xlsx'
            $picker.Title = '选择 XLSX 信息表（会自动识别模板类型）'
            if ($picker.ShowDialog() -eq $true) { Apply-WorkbookSelection -WorkbookPath $picker.FileName; & $refresh }
        }
        catch { [System.Windows.MessageBox]::Show("无法更改 XLSX 信息表：$($_.Exception.Message)",'更改失败','OK','Warning') }
    })
    $OpenWorkbook.Add_Click({ $book = Get-ActiveWorkbook; if (Test-Path -LiteralPath $book -PathType Leaf) { Start-Process -FilePath $book } else { [System.Windows.MessageBox]::Show('当前没有可打开的 XLSX 信息表。','提示','OK','Information') } })
    $ChooseImageFolder.Add_Click({
        try {
            if ($script:activeTemplateKey -eq 'external') { [System.Windows.MessageBox]::Show('外部模板包的图片目录由 XLSX 指定的图片文件夹名称决定。请使用下方“外部模板包目录”进行更改。','提示','OK','Information'); return }
            $selected = Select-AppFolder -Title '选择 PNG 图片文件夹' -InitialPath (Get-ActiveImageFolder)
            if (-not [string]::IsNullOrWhiteSpace($selected)) { Set-ActiveImageFolder -Path $selected; & $refresh }
        }
        catch { [System.Windows.MessageBox]::Show("无法更改图片目录：$($_.Exception.Message)",'更改失败','OK','Warning') }
    })
    $OpenImageFolder.Add_Click({ $folder = Get-ActiveImageFolder; New-Item -ItemType Directory -Path $folder -Force | Out-Null; Start-Process -FilePath explorer.exe -ArgumentList $folder })
    $ChooseOutputFolder.Add_Click({ try { $selected = Select-AppFolder -Title '选择 PSB 源文件输出目录' -InitialPath $outputFolder; if (-not [string]::IsNullOrWhiteSpace($selected)) { Set-OutputFolder -Path $selected; & $refresh } } catch { [System.Windows.MessageBox]::Show("无法更改输出位置：$($_.Exception.Message)",'更改失败','OK','Warning') } })
    $OpenOutputFolder.Add_Click({ New-Item -ItemType Directory -Path $outputFolder -Force | Out-Null; Start-Process -FilePath explorer.exe -ArgumentList $outputFolder })
    $ChooseExternalRoot.Add_Click({ try { $selected = Select-AppFolder -Title '选择外部投放模板包总目录' -InitialPath $externalPackageRoot; if (-not [string]::IsNullOrWhiteSpace($selected)) { Set-ExternalPackageRoot -Path $selected; $script:externalPackage = $null; $script:selectedInfoWorkbook = ''; Save-AppPathSettings; [void](Set-ActiveTemplateMode); & $refresh } } catch { [System.Windows.MessageBox]::Show("无法更改外部模板包目录：$($_.Exception.Message)",'更改失败','OK','Warning') } })
    $OpenExternalRoot.Add_Click({ New-Item -ItemType Directory -Path $externalPackageRoot -Force | Out-Null; Start-Process -FilePath explorer.exe -ArgumentList $externalPackageRoot })
    $CloseManager.Add_Click({ $dialogWindow.Close() })
    & $refresh
    [void]$dialogWindow.ShowDialog()
}

function Select-PngForSelectedRow { param([string]$PropertyName)
    $row=$QueueGrid.SelectedItem; if ($null -eq $row) { [void][System.Windows.MessageBox]::Show('请先选中一条记录。','提示','OK','Information'); return }
    try {
        $dialog=New-Object Microsoft.Win32.OpenFileDialog
        $dialog.InitialDirectory=Get-ActiveImageFolder
        $dialog.Filter='PNG 图片|*.png'
        $selected=$dialog.ShowDialog()
        if ($selected -eq $true) { $row.$PropertyName=$dialog.FileName; [void]$QueueGrid.Items.Refresh() }
    }
    catch { [void][System.Windows.MessageBox]::Show("无法选择 PNG 图片：$($_.Exception.Message)",'选择失败','OK','Warning') }
}
function Import-ImagesIntoQueue {
    $images=@(Get-ChildItem -LiteralPath $imageFolder -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension.ToLowerInvariant() -eq '.png' } | Sort-Object Name)
    if ($images.Count -eq 0) { [System.Windows.MessageBox]::Show('“替换图”文件夹中没有 PNG 图片。','提示','OK','Warning'); return $false }
    $queue.Clear(); foreach ($image in $images) { $row=New-QueueRow ($queue.Count+1); $row.VehicleImage=$image.FullName; [void]$queue.Add($row) }; $QueueGrid.Items.Refresh(); return $true
}
function Import-XlsxInfoIntoQueue {
    $book = Get-ActiveWorkbook
    if ($script:activeTemplateKey -eq 'external' -and $null -eq $script:externalPackage) { [void][System.Windows.MessageBox]::Show('请先选择包含“外部模板包配置”的 XLSX 信息表。','提示','OK','Warning'); return }
    try { $rows=if ($script:activeTemplateKey -eq 'vehicle') { @(Read-VehicleTemplateXlsxRows $book) } elseif ($script:activeTemplateKey -eq 'size') { @(Read-SizeTemplateXlsxRows $book) } elseif ($script:activeTemplateKey -eq 'external') { @(Read-ExternalTemplatePackageRows -WorkbookPath $book -Manifest $script:externalPackage) } else { @(Read-XlsxInfoRows $book) } } catch { [void][System.Windows.MessageBox]::Show("无法导入 XLSX 信息：$($_.Exception.Message)",'导入失败','OK','Warning'); return }
    $rows = @($rows)
    $rowCount = $rows.Count
    if ($rowCount -eq 0) { [void][System.Windows.MessageBox]::Show('XLSX 中没有可导入的任务行；完全空白行会自动忽略。','提示','OK','Information'); return }
    $queue.Clear(); foreach ($item in $rows) { $row=New-QueueRow ($queue.Count+1); if ($script:activeTemplateKey -eq 'vehicle') { $row.Car1Image=$item.Car1Image; $row.Car2Image=$item.Car2Image; $row.Model=$item.Model; $row.Year=$item.Year; $row.ArtboardName=$item.ArtboardName } elseif ($script:activeTemplateKey -eq 'size') { $row.SizeTitle=$item.SizeTitle; $row.RearWiper1=$item.RearWiper1; $row.FrontWiper1=$item.FrontWiper1; $row.FrontWiper2=$item.FrontWiper2; $row.ArtboardName=$item.ArtboardName } elseif ($script:activeTemplateKey -eq 'external') { for ($fieldIndex=0; $fieldIndex -lt @($script:externalPackage.Fields).Count; $fieldIndex++) { $field=$script:externalPackage.Fields[$fieldIndex]; $row.(Get-ExternalFieldProperty $fieldIndex)=[string]$item.Values.PSObject.Properties[$field.Key].Value }; $row.ArtboardName=$item.ArtboardName } else { $row.VehicleImage=$item.VehicleImage; $row.Brand=$item.Brand; $row.Model=$item.Model; $row.Year=$item.Year; $row.AdditionalInfo=$item.AdditionalInfo; $row.VehicleFit=$item.VehicleFit }; [void]$queue.Add($row) }; $QueueGrid.Items.Refresh()
    if ($script:activeTemplateKey -in @('vehicle','size','external')) { $message='已导入 {0} 条任务；画板名称严格使用填写的“画板命名”。' -f $rowCount } else { $message='已导入 {0} 条任务；画板名称按“序号_品牌_型号_年份”生成。' -f $rowCount }; [void][System.Windows.MessageBox]::Show($message,'导入完成','OK','Information')
}

function Get-ExternalQueueValue {
    param($Row, [int]$FieldIndex)
    return ([string]$Row.(Get-ExternalFieldProperty $FieldIndex)).Trim()
}

function Test-ExternalQueueRow {
    param($Row, $Names)

    if ($null -eq $script:externalPackage) { throw '尚未选择外部模板包信息表。' }
    foreach ($fieldIndex in 0..(@($script:externalPackage.Fields).Count - 1)) {
        $field = $script:externalPackage.Fields[$fieldIndex]
        $value = Get-ExternalQueueValue -Row $Row -FieldIndex $fieldIndex
        if ($field.Required -and [string]::IsNullOrWhiteSpace($value)) { throw "第 $($Row.Sequence) 条记录不完整：[$($field.Column)] 为必填。" }
        if ($field.Type -eq 'image' -and -not [string]::IsNullOrWhiteSpace($value)) {
            if (-not (Test-Path -LiteralPath $value -PathType Leaf) -or [System.IO.Path]::GetExtension($value).ToLowerInvariant() -ne '.png') { throw "第 $($Row.Sequence) 条的 [$($field.Column)] 必须是存在的 PNG 图片。" }
        }
        if ($field.Type -in @('smartobjectchoice','groupchoice','childgroupchoice') -and -not [string]::IsNullOrWhiteSpace($value) -and @($field.Options) -notcontains $value) {
            throw "第 $($Row.Sequence) 条的 [$($field.Column)] 必须选择：$(@($field.Options) -join '、')。"
        }
    }
    if ([string]::IsNullOrWhiteSpace($Row.ArtboardName)) { throw "第 $($Row.Sequence) 条记录不完整：[$($script:externalPackage.ArtboardNameColumn)] 为必填。" }
    if ($Row.ArtboardName.Length -gt 180 -or $Row.ArtboardName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or -not $Names.Add($Row.ArtboardName)) { throw "第 $($Row.Sequence) 条的画板命名无效或重复。" }
}

function Convert-ExternalQueueRowToJob {
    param($Row)

    $values = [ordered]@{}
    for ($fieldIndex = 0; $fieldIndex -lt @($script:externalPackage.Fields).Count; $fieldIndex++) {
        $field = $script:externalPackage.Fields[$fieldIndex]
        $value = Get-ExternalQueueValue -Row $Row -FieldIndex $fieldIndex
        if ($field.Type -eq 'image' -and -not [string]::IsNullOrWhiteSpace($value)) { $value = [System.IO.Path]::GetFullPath($value) }
        $values[$field.Key] = $value
    }
    return [ordered]@{ sequence=$Row.Sequence; artboardName=$Row.ArtboardName; values=$values }
}

function New-ExternalTemplateTaskConfig {
    param([string]$OutputName, $Jobs)

    $templatePath = Get-ExternalTemplatePath
    if (-not (Test-Path -LiteralPath $templatePath -PathType Leaf)) { throw '未选择与 XLSX 匹配的 PSD/PSB 模板。请先点击“选择 PSD/PSB 模板”。' }
    $externalOutputFolder = Join-Path (Join-Path $outputFolder '外部模板包') $script:externalPackage.PackageName
    $fields = @($script:externalPackage.Fields | ForEach-Object { [ordered]@{ key=$_.Key; layer=$_.Layer; type=$_.Type; required=[bool]$_.Required; options=@($_.Options) } })
    return [ordered]@{
        templateMode='externalTemplatePackage'; photoshopExecutable=$photoshopExecutable; photoshopProgId=$photoshopProgId; expectedPhotoshopVersionPrefix=$expectedPhotoshopVersionPrefix
        templatePath=$templatePath; outputDirectory=$externalOutputFolder; outputName=$OutputName; columns=5
        artboardGapPx=$script:externalPackage.ArtboardGapPx; artboardWidthPx=$script:externalPackage.ArtboardWidthPx; artboardHeightPx=$script:externalPackage.ArtboardHeightPx
        layerMap=[ordered]@{ rootGroup=$script:externalPackage.RootGroup; fields=$fields }; jobs=$Jobs
    }
}

# 独立 PSD 模式扩展：保留既有画板模板解析，只在 XLSX 明确声明
# outputMode=individualPsd 时启用两端分别保存的安全流程。
$script:ReadArtboardExternalManifest = ${function:Read-ExternalTemplatePackageManifest}
$script:SetArtboardTemplateMode = ${function:Set-ActiveTemplateMode}
$script:NewArtboardExternalTaskConfig = ${function:New-ExternalTemplateTaskConfig}

function Get-IndividualPsdManifestText {
    param([string]$WorkbookPath)
    if (-not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) { throw "未找到 XLSX 信息表：$WorkbookPath" }
    $fileStream = New-Object System.IO.FileStream($WorkbookPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $archive = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    try {
        $sharedStrings = [System.Collections.Generic.List[string]]::new()
        $sharedXml = Read-OpenXmlEntry $archive 'xl/sharedStrings.xml'
        if ($null -ne $sharedXml) { foreach ($item in @($sharedXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'si' })) { [void]$sharedStrings.Add([string]$item.InnerText) } }
        $sheetXml = Read-OpenXmlEntry $archive 'xl/worksheets/sheet1.xml'
        if ($null -eq $sheetXml) { throw 'XLSX 缺少第一个工作表。' }
        $sheetData = @($sheetXml.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'sheetData' }) | Select-Object -First 1
        if ($null -eq $sheetData) { throw 'XLSX 中没有可读取的数据行。' }
        foreach ($rowNode in @($sheetData.ChildNodes | Where-Object { $_.LocalName -eq 'row' })) {
            $values = @{ A = ''; B = '' }
            foreach ($cell in @($rowNode.ChildNodes | Where-Object { $_.LocalName -eq 'c' })) {
                $column = [regex]::Match([string]$cell.GetAttribute('r'), '^[A-Z]+').Value
                if ($values.ContainsKey($column)) { $values[$column] = (Get-XlsxCellText $cell $sharedStrings).Trim() }
            }
            if ($values.A -eq '外部模板包配置') { return $values.B }
        }
        return ''
    }
    finally { $archive.Dispose(); $fileStream.Dispose() }
}

function Read-ExternalTemplatePackageManifest {
    param([string]$WorkbookPath)
    $manifestText = Get-IndividualPsdManifestText -WorkbookPath $WorkbookPath
    if ([string]::IsNullOrWhiteSpace($manifestText)) { return & $script:ReadArtboardExternalManifest $WorkbookPath }
    try { $manifest = $manifestText | ConvertFrom-Json -ErrorAction Stop }
    catch { throw '“外部模板包配置”不是有效 JSON。请重新使用 Codex 生成的新智能表格。' }
    $mode = (Get-PackagePropertyText $manifest 'outputMode').ToLowerInvariant()
    if ($mode -ne 'individualpsd') { return & $script:ReadArtboardExternalManifest $WorkbookPath }

    $schema = Get-PackagePropertyText $manifest 'schema'
    $packageName = Get-PackagePropertyText $manifest 'packageName'
    $templateFile = Get-PackagePropertyText $manifest 'templateFile'
    $rootGroup = Get-PackagePropertyText $manifest 'rootGroup'
    $artboardNameColumn = Get-PackagePropertyText $manifest 'artboardNameColumn'
    if ($schema -ne 'OfflinePsTemplatePackageV1') { throw '外部模板包配置版本不受支持。需要：OfflinePsTemplatePackageV1。' }
    if ([string]::IsNullOrWhiteSpace($packageName) -or $packageName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or $packageName.Contains('\') -or $packageName.Contains('/')) { throw '外部模板包的 packageName 无效。' }
    if ([string]::IsNullOrWhiteSpace($templateFile) -or $templateFile -match '[\\/:]' -or $templateFile.Contains('..') -or [System.IO.Path]::GetExtension($templateFile).ToLowerInvariant() -notin @('.psb','.psd')) { throw '外部模板包的 templateFile 必须是模板文件名（.psb 或 .psd）。' }
    if ([string]::IsNullOrWhiteSpace($rootGroup) -or [string]::IsNullOrWhiteSpace($artboardNameColumn)) { throw '外部模板包缺少 rootGroup 或电脑端保存文件名列。' }
    try { $width = [int](Get-PackagePropertyText $manifest 'artboardWidthPx'); $height = [int](Get-PackagePropertyText $manifest 'artboardHeightPx'); $gap = [int](Get-PackagePropertyText $manifest 'artboardGapPx') }
    catch { throw '外部模板包的尺寸参数不是有效数字。' }
    if ($width -lt 1 -or $height -lt 1 -or $gap -lt 0) { throw '外部模板包的尺寸参数无效。' }

    $rawFields = @($manifest.fields)
    if ($rawFields.Count -lt 1 -or $rawFields.Count -gt 8) { throw '独立 PSD 模板包只能包含 1 到 8 个字段。' }
    $keys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $columns = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $fields = @()
    foreach ($field in $rawFields) {
        $key = Get-PackagePropertyText $field 'key'; $column = Get-PackagePropertyText $field 'column'; $layer = Get-PackagePropertyText $field 'layer'; $type = (Get-PackagePropertyText $field 'type').ToLowerInvariant(); $requiredText = (Get-PackagePropertyText $field 'required').ToLowerInvariant()
        if ($key -notmatch '^[A-Za-z][A-Za-z0-9_]{0,31}$' -or -not $keys.Add($key)) { throw "独立 PSD 字段 key 无效或重复：$key" }
        if ([string]::IsNullOrWhiteSpace($column) -or $column -eq $artboardNameColumn -or -not $columns.Add($column)) { throw "独立 PSD 字段列名无效或重复：$column" }
        if ($type -notin @('image','text','outputname')) { throw "独立 PSD 字段 [$key] 的 type 必须是 image、text 或 outputName。" }
        if ($type -in @('image','text') -and [string]::IsNullOrWhiteSpace($layer)) { throw "独立 PSD 字段 [$key] 缺少目标图层。" }
        if ($type -eq 'outputname') { $layer = '' }
        $fields += [pscustomobject]@{ Key=$key; Column=$column; Layer=$layer; Type=$type; Required=($requiredText -notin @('false','0','no')) }
    }

    $rawTemplates = @($manifest.individualPsdTemplates)
    if ($rawTemplates.Count -ne 2) { throw '这套双端模板必须配置电脑端与手机端共 2 个独立 PSD 输出模板。' }
    $templateKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $templates = @()
    foreach ($item in $rawTemplates) {
        $key = Get-PackagePropertyText $item 'key'; $displayName = Get-PackagePropertyText $item 'displayName'; $itemTemplateFile = Get-PackagePropertyText $item 'templateFile'; $itemRootGroup = Get-PackagePropertyText $item 'rootGroup'; $outputNameSource = Get-PackagePropertyText $item 'outputNameSource'
        if ($key -notmatch '^[A-Za-z][A-Za-z0-9_]{0,31}$' -or -not $templateKeys.Add($key)) { throw "独立 PSD 输出模板 key 无效或重复：$key" }
        if ([string]::IsNullOrWhiteSpace($displayName)) { $displayName = $key }
        if ([string]::IsNullOrWhiteSpace($itemTemplateFile) -or $itemTemplateFile -match '[\\/:]' -or $itemTemplateFile.Contains('..') -or [System.IO.Path]::GetExtension($itemTemplateFile).ToLowerInvariant() -notin @('.psb','.psd')) { throw "独立 PSD 输出模板 [$key] 的 templateFile 无效。" }
        if ($outputNameSource -ne 'artboardName' -and @($fields | Where-Object { $_.Key -eq $outputNameSource -and $_.Type -eq 'outputname' }).Count -ne 1) { throw "独立 PSD 输出模板 [$key] 的 outputNameSource 无效。" }
        $templates += [pscustomobject]@{ Key=$key; DisplayName=$displayName; TemplateFile=$itemTemplateFile; RootGroup=$itemRootGroup; OutputNameSource=$outputNameSource }
    }
    $imageFolderName = Get-PackagePropertyText $manifest 'imageFolderName'; if ([string]::IsNullOrWhiteSpace($imageFolderName)) { $imageFolderName = $packageName }
    $outputPrefix = Get-PackagePropertyText $manifest 'outputPrefix'; if ([string]::IsNullOrWhiteSpace($outputPrefix)) { $outputPrefix = $packageName }
    return [pscustomobject]@{ Schema=$schema; PackageName=$packageName; TemplateFile=$templateFile; RootGroup=$rootGroup; ArtboardNameColumn=$artboardNameColumn; ArtboardWidthPx=$width; ArtboardHeightPx=$height; ArtboardGapPx=$gap; ImageFolderName=$imageFolderName; OutputPrefix=$outputPrefix; OutputMode='individualpsd'; IndividualPsdTemplates=@($templates); Fields=@($fields); WorkbookPath=[System.IO.Path]::GetFullPath($WorkbookPath) }
}

function Set-ExternalGridColumns {
    $fields = @(); if ($null -ne $script:externalPackage -and $null -ne $script:externalPackage.Fields) { $fields = @($script:externalPackage.Fields) }
    for ($index = 0; $index -lt 8; $index++) { if ($index -lt $fields.Count) { Set-GridColumn ($index + 1) $fields[$index].Column (Get-ExternalFieldProperty $index) $true } else { Set-GridColumn ($index + 1) '' '' $false } }
    $finalHeader = '画板命名'; if ($null -ne $script:externalPackage -and -not [string]::IsNullOrWhiteSpace($script:externalPackage.ArtboardNameColumn)) { $finalHeader = $script:externalPackage.ArtboardNameColumn }
    Set-GridColumn 9 $finalHeader 'ArtboardName' $true
}

function Set-ActiveTemplateMode {
    param([switch]$PreserveExternalPackage)
    if ($PreserveExternalPackage) { & $script:SetArtboardTemplateMode -PreserveExternalPackage } else { & $script:SetArtboardTemplateMode }
    if ($script:activeTemplateKey -ne 'external') { Set-GridColumn 9 '' '' $false }
    if ($script:activeTemplateKey -eq 'external' -and $null -ne $script:externalPackage -and $script:externalPackage.OutputMode -eq 'individualpsd') {
        Set-ExternalGridColumns
        $Headline.Text = $script:externalPackage.PackageName + ' · 双端独立 PSD 批量替换'
        $Subtitle.Text = '每条记录分别保存电脑端与手机端 PSD。图片只接受 PNG 并替换智能对象内容；文字保持原字体、位置和图层性质。'
        $LayoutHint.Text = '文件名严格使用 XLSX 的“' + $script:externalPackage.ArtboardNameColumn + '”及手机端保存文件名；不建立画板，不合并成 PSB。'
        $OutputNameLabel.Text = '批次标记（可空）：'
        $OutputName.Text = $script:externalPackage.OutputPrefix + '_' + (Get-Date -Format 'yyyyMMdd-HHmm')
        $Generate.Content = '生成独立 PSD 源文件'
    }
}

function New-ExternalTemplateTaskConfig {
    param([string]$OutputName, $Jobs)
    if ($null -eq $script:externalPackage -or $script:externalPackage.OutputMode -ne 'individualpsd') { return & $script:NewArtboardExternalTaskConfig -OutputName $OutputName -Jobs $Jobs }
    $externalOutputFolder = Join-Path (Join-Path $outputFolder '外部模板包') $script:externalPackage.PackageName
    $fields = @($script:externalPackage.Fields | ForEach-Object { [ordered]@{ key=$_.Key; layer=$_.Layer; type=$_.Type; required=[bool]$_.Required; options=@($_.Options) } })
    $templates = @()
    foreach ($item in @($script:externalPackage.IndividualPsdTemplates)) {
        $templatePath = Join-Path $externalTemplateFolder $item.TemplateFile
        if (-not (Test-Path -LiteralPath $templatePath -PathType Leaf)) { throw "未找到独立 PSD 模板 [$($item.DisplayName)]：$templatePath。请将模板放入 05_外部投放模板包\01_模板。" }
        $templates += [ordered]@{ key=$item.Key; displayName=$item.DisplayName; templatePath=$templatePath; rootGroup=$item.RootGroup; outputNameSource=$item.OutputNameSource }
    }
    return [ordered]@{ templateMode='externalIndividualPsd'; photoshopExecutable=$photoshopExecutable; photoshopProgId=$photoshopProgId; expectedPhotoshopVersionPrefix=$expectedPhotoshopVersionPrefix; outputDirectory=$externalOutputFolder; outputTag=$OutputName; fields=$fields; templates=$templates; jobs=$Jobs }
}
# 组选择扩展：支持同级包装型号切换，以及“型号组 + 大中小”两级白底切换。
# 仅修改每个批量副本的 visible 状态，不移动、变换或重建图层。
$script:ReadLegacyExternalManifest = ${function:Read-ExternalTemplatePackageManifest}
$script:SetLegacyExternalTemplateMode = ${function:Set-ActiveTemplateMode}
$script:NewLegacyExternalTaskConfig = ${function:New-ExternalTemplateTaskConfig}

function Get-ExternalManifestText {
    param([string]$WorkbookPath)
    return Get-IndividualPsdManifestText -WorkbookPath $WorkbookPath
}

function Get-ExternalManifestInteger {
    param($Manifest, [string]$Name, [int]$DefaultValue, [int]$Minimum, [int]$Maximum)
    $text = Get-PackagePropertyText $Manifest $Name
    if ([string]::IsNullOrWhiteSpace($text)) { return $DefaultValue }
    try { $value = [int]$text } catch { throw "外部模板包的 $Name 不是有效整数。" }
    if ($value -lt $Minimum -or $value -gt $Maximum) { throw "外部模板包的 $Name 必须在 $Minimum 到 $Maximum 之间。" }
    return $value
}

function Read-ExternalTemplatePackageManifest {
    param([string]$WorkbookPath)

    $manifestText = Get-ExternalManifestText -WorkbookPath $WorkbookPath
    if ([string]::IsNullOrWhiteSpace($manifestText)) { return & $script:ReadLegacyExternalManifest $WorkbookPath }
    try { $manifest = $manifestText | ConvertFrom-Json -ErrorAction Stop }
    catch { throw '“外部模板包配置”不是有效 JSON。请重新使用生成的信息表。' }
    if ((Get-PackagePropertyText $manifest 'outputMode').ToLowerInvariant() -eq 'individualpsd') { return & $script:ReadLegacyExternalManifest $WorkbookPath }

    $schema = Get-PackagePropertyText $manifest 'schema'
    $packageName = Get-PackagePropertyText $manifest 'packageName'
    $templateFile = Get-PackagePropertyText $manifest 'templateFile'
    $rootGroup = Get-PackagePropertyText $manifest 'rootGroup'
    $artboardNameColumn = Get-PackagePropertyText $manifest 'artboardNameColumn'
    if ($schema -ne 'OfflinePsTemplatePackageV1') { throw '外部模板包配置版本不受支持。需要：OfflinePsTemplatePackageV1。' }
    if ([string]::IsNullOrWhiteSpace($packageName) -or $packageName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or $packageName.Contains('\') -or $packageName.Contains('/')) { throw '外部模板包的 packageName 无效。' }
    if ([string]::IsNullOrWhiteSpace($templateFile) -or $templateFile -match '[\\/:]' -or $templateFile.Contains('..') -or [System.IO.Path]::GetExtension($templateFile).ToLowerInvariant() -notin @('.psb','.psd')) { throw '外部模板包的 templateFile 必须是模板文件名（.psb 或 .psd）。' }
    if ([string]::IsNullOrWhiteSpace($rootGroup) -or [string]::IsNullOrWhiteSpace($artboardNameColumn)) { throw '外部模板包缺少 rootGroup 或 artboardNameColumn。' }

    try { $width = [int](Get-PackagePropertyText $manifest 'artboardWidthPx'); $height = [int](Get-PackagePropertyText $manifest 'artboardHeightPx'); $gap = [int](Get-PackagePropertyText $manifest 'artboardGapPx') }
    catch { throw '外部模板包的画板宽、高或间距不是有效数字。' }
    if ($width -lt 1 -or $height -lt 1 -or $gap -lt 0) { throw '外部模板包的画板宽、高或间距无效。' }
    $columns = Get-ExternalManifestInteger -Manifest $manifest -Name 'artboardColumns' -DefaultValue 5 -Minimum 1 -Maximum 10
    $perFile = Get-ExternalManifestInteger -Manifest $manifest -Name 'artboardsPerFile' -DefaultValue 20 -Minimum 1 -Maximum 60
    if (($perFile % $columns) -ne 0) { throw '外部模板包的 artboardsPerFile 必须能被 artboardColumns 整除。' }

    $rawFields = @($manifest.fields)
    if ($rawFields.Count -lt 1 -or $rawFields.Count -gt 8) { throw '外部模板包只能包含 1 到 8 个替换字段。' }
    $seenKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $seenColumns = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $normalizedFields = @()
    foreach ($field in $rawFields) {
        $key = Get-PackagePropertyText $field 'key'
        $column = Get-PackagePropertyText $field 'column'
        $layer = Get-PackagePropertyText $field 'layer'
        $type = (Get-PackagePropertyText $field 'type').ToLowerInvariant()
        $requiredText = (Get-PackagePropertyText $field 'required').ToLowerInvariant()
        $required = -not ($requiredText -in @('false','0','no'))
        $hideWhenEmptyText = (Get-PackagePropertyText $field 'hideWhenEmpty').ToLowerInvariant()
        $hideWhenEmpty = $hideWhenEmptyText -in @('true','1','yes')
        if ($key -notmatch '^[A-Za-z][A-Za-z0-9_]{0,31}$' -or -not $seenKeys.Add($key)) { throw "外部模板包字段 key 无效或重复：$key" }
        if ([string]::IsNullOrWhiteSpace($column) -or -not $seenColumns.Add($column) -or $column -eq $artboardNameColumn) { throw "外部模板包字段 column 无效或重复：$column" }
        if ([string]::IsNullOrWhiteSpace($layer) -or $type -notin @('image','text','smartobjecttext','smartobjectchoice','groupchoice','childgroupchoice','dependentgroupchoice')) { throw "外部模板包字段 $key 的 layer 或 type 无效。" }
        if ($hideWhenEmpty -and $type -ne 'text') { throw "外部模板包字段 $key 的 hideWhenEmpty 只能用于 text。" }
        $optionValues = @()
        if ($type -in @('smartobjectchoice','groupchoice','childgroupchoice','dependentgroupchoice')) {
            $optionsProperty = $field.PSObject.Properties['options']
            if ($null -eq $optionsProperty -or $null -eq $optionsProperty.Value) { throw "外部模板包字段 $key 缺少 options。" }
            $seenOptions = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($rawOption in @($optionsProperty.Value)) {
                $optionValue = ([string]$rawOption).Trim()
                if ([string]::IsNullOrWhiteSpace($optionValue) -or -not $seenOptions.Add($optionValue)) { throw "外部模板包字段 $key 的 options 无效或重复。" }
                $optionValues += $optionValue
            }
            if ($optionValues.Count -lt 2) { throw "外部模板包字段 $key 至少需要两个可选项。" }
        }
        $innerTextLayer = ''
        if ($type -eq 'smartobjecttext') {
            $innerTextLayer = Get-PackagePropertyText $field 'innerTextLayer'
            if ([string]::IsNullOrWhiteSpace($innerTextLayer)) { throw "外部模板包字段 $key 缺少 innerTextLayer。" }
        }
        $linkedLayers = @(); $linkedDeleteLayers = @()
        foreach ($linkedPropertyName in @('linkedLayers','linkedDeleteLayers')) {
            $linkedProperty = $field.PSObject.Properties[$linkedPropertyName]
            if ($null -eq $linkedProperty -or $null -eq $linkedProperty.Value) { continue }
            if ($type -ne 'groupchoice') { throw "外部模板包字段 $key 的 $linkedPropertyName 只能用于 groupchoice。" }
            $seenLinkedLayers = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($rawLinkedLayer in @($linkedProperty.Value)) {
                $linkedLayer = ([string]$rawLinkedLayer).Trim()
                if ([string]::IsNullOrWhiteSpace($linkedLayer) -or -not $seenLinkedLayers.Add($linkedLayer)) { throw "外部模板包字段 $key 的 $linkedPropertyName 包含无效或重复图层名。" }
                if ($linkedPropertyName -eq 'linkedLayers') { $linkedLayers += $linkedLayer }
                else { $linkedDeleteLayers += $linkedLayer }
            }
        }
        $layerPath = @()
        $layerPathProperty = $field.PSObject.Properties['layerPath']
        if ($null -ne $layerPathProperty -and $null -ne $layerPathProperty.Value) {
            foreach ($rawPathPart in @($layerPathProperty.Value)) {
                if ($rawPathPart -is [byte] -or $rawPathPart -is [int16] -or $rawPathPart -is [int32] -or $rawPathPart -is [int64]) {
                    if ([int]$rawPathPart -lt 0) { throw "外部模板包字段 $key 的 layerPath 索引不能为负数。" }
                    $layerPath += [int]$rawPathPart
                } else {
                    $pathName = ([string]$rawPathPart).Trim()
                    if ([string]::IsNullOrWhiteSpace($pathName)) { throw "外部模板包字段 $key 的 layerPath 包含空层级。" }
                    $layerPath += $pathName
                }
            }
            if ($layerPath.Count -lt 1 -or $layerPath.Count -gt 8) { throw "外部模板包字段 $key 的 layerPath 必须包含 1 到 8 个层级。" }
        }
        $parentField = ''
        $childOrder = @()
        if ($type -eq 'childgroupchoice') {
            $parentField = Get-PackagePropertyText $field 'parentField'
            if ($parentField -notmatch '^[A-Za-z][A-Za-z0-9_]{0,31}$') { throw "外部模板包字段 $key 的 parentField 无效。" }
            $childOrderProperty = $field.PSObject.Properties['childOrder']
            if ($null -eq $childOrderProperty -or $null -eq $childOrderProperty.Value) { throw "外部模板包字段 $key 缺少 childOrder。" }
            foreach ($rawChild in @($childOrderProperty.Value)) { $childOrder += ([string]$rawChild).Trim() }
            if ($childOrder.Count -ne $optionValues.Count -or (@($childOrder | Sort-Object -Unique).Count -ne $optionValues.Count) -or @($childOrder | Where-Object { $optionValues -notcontains $_ }).Count -gt 0) { throw "外部模板包字段 $key 的 childOrder 必须与 options 一一对应。" }
        }
        $childGroupSuffix = ''
        if ($type -eq 'dependentgroupchoice') {
            $parentField = Get-PackagePropertyText $field 'parentField'
            if ($parentField -notmatch '^[A-Za-z][A-Za-z0-9_]{0,31}$') { throw "外部模板包字段 $key 的 parentField 无效。" }
            $childGroupSuffix = Get-PackagePropertyText $field 'childGroupSuffix'
            if ($childGroupSuffix -notmatch '^[1-9][0-9]*$') { throw "外部模板包字段 $key 的 childGroupSuffix 必须为正整数。" }
        }
        $normalizedFields += [pscustomobject]@{ Key=$key; Column=$column; Layer=$layer; Type=$type; Required=$required; HideWhenEmpty=$hideWhenEmpty; Options=@($optionValues); InnerTextLayer=$innerTextLayer; LinkedLayers=@($linkedLayers); LinkedDeleteLayers=@($linkedDeleteLayers); LayerPath=@($layerPath); ParentField=$parentField; ChildOrder=@($childOrder); ChildGroupSuffix=$childGroupSuffix }
    }
    foreach ($field in @($normalizedFields | Where-Object { $_.Type -eq 'childgroupchoice' })) {
        $parents = @($normalizedFields | Where-Object { $_.Key -eq $field.ParentField -and $_.Type -eq 'groupchoice' })
        if ($parents.Count -ne 1) { throw "外部模板包字段 $($field.Key) 的 parentField 必须引用同一模板中的 groupchoice 字段。" }
    }
    foreach ($field in @($normalizedFields | Where-Object { $_.Type -eq 'dependentgroupchoice' })) {
        $parents = @($normalizedFields | Where-Object { $_.Key -eq $field.ParentField -and $_.Type -eq 'groupchoice' })
        if ($parents.Count -ne 1) { throw "外部模板包字段 $($field.Key) 的 parentField 必须引用同一模板中的 groupchoice 字段。" }
    }
    $imageFolderName = Get-PackagePropertyText $manifest 'imageFolderName'; if ([string]::IsNullOrWhiteSpace($imageFolderName)) { $imageFolderName = $packageName }
    if ($imageFolderName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or $imageFolderName.Contains('\') -or $imageFolderName.Contains('/')) { throw '外部模板包的 imageFolderName 无效。' }
    $outputPrefix = Get-PackagePropertyText $manifest 'outputPrefix'; if ([string]::IsNullOrWhiteSpace($outputPrefix)) { $outputPrefix = $packageName }
    return [pscustomobject]@{ Schema=$schema; PackageName=$packageName; TemplateFile=$templateFile; RootGroup=$rootGroup; ArtboardNameColumn=$artboardNameColumn; ArtboardWidthPx=$width; ArtboardHeightPx=$height; ArtboardGapPx=$gap; ArtboardColumns=$columns; ArtboardsPerFile=$perFile; ImageFolderName=$imageFolderName; OutputPrefix=$outputPrefix; OutputMode='artboards'; Fields=@($normalizedFields); WorkbookPath=[System.IO.Path]::GetFullPath($WorkbookPath) }
}

function Update-ExternalTemplateCompatibilityOverrides {
    param($Package)

    # The current 5P normal white-background template moved the packaging text
    # out of smart object "图层 13" into the normal text layer "数字". Keep the
    # existing workbook and its “包装文字” column unchanged; only alter the
    # in-memory mapping for this exact template file.
    if ($null -ne $Package -and $Package.TemplateFile -ieq '5P普通套装白底脚本模板.psd') {
        foreach ($field in @($Package.Fields)) {
            if ($field.Key -eq 'packageText' -and $field.Column -eq '包装文字') {
                $field.Layer = '数字'
                $field.Type = 'text'
                $field.InnerTextLayer = ''
                $field.LayerPath = @()
            }
        }
    }
    return $Package
}

function Resolve-XlsxImagePath {
    param([string]$ImageValue, [string]$PreferredFolder, [string]$WorkbookPath)
    $ImageValue = (($ImageValue -replace '[\x00-\x1F]+', ' ') -replace '\s{2,}', ' ').Trim()
    if ([string]::IsNullOrWhiteSpace($ImageValue)) { return '' }
    try { $extension = [System.IO.Path]::GetExtension($ImageValue) } catch { throw "图片文件名包含不支持的字符：$ImageValue" }
    if ($extension.ToLowerInvariant() -ne '.png') { throw "图片必须为 PNG：$ImageValue" }
    if ([System.IO.Path]::IsPathRooted($ImageValue) -and (Test-Path -LiteralPath $ImageValue -PathType Leaf)) { return [System.IO.Path]::GetFullPath($ImageValue) }
    $relativeToWorkbook = Join-Path (Split-Path -Parent $WorkbookPath) $ImageValue
    if (Test-Path -LiteralPath $relativeToWorkbook -PathType Leaf) { return [System.IO.Path]::GetFullPath($relativeToWorkbook) }
    $fileName = [System.IO.Path]::GetFileName($ImageValue)
    $preferredPath = Join-Path $PreferredFolder $fileName
    if (Test-Path -LiteralPath $preferredPath -PathType Leaf) { return $preferredPath }
    $adjacentPath = Join-Path (Split-Path -Parent $WorkbookPath) $fileName
    if (Test-Path -LiteralPath $adjacentPath -PathType Leaf) { return $adjacentPath }
    return $preferredPath
}

function Test-ExternalQueueRow {
    param($Row, $Names)
    if ($null -eq $script:externalPackage) { throw '尚未选择可识别的 XLSX 信息表。' }
    $fields = @($script:externalPackage.Fields)
    for ($fieldIndex = 0; $fieldIndex -lt $fields.Count; $fieldIndex++) {
        $field = $fields[$fieldIndex]; $value = Get-ExternalQueueValue -Row $Row -FieldIndex $fieldIndex
        if ($field.Required -and [string]::IsNullOrWhiteSpace($value)) { throw "第 $($Row.Sequence) 条记录不完整：[$($field.Column)] 为必填。" }
        if ($field.Type -eq 'image' -and -not [string]::IsNullOrWhiteSpace($value)) { if (-not (Test-Path -LiteralPath $value -PathType Leaf) -or [System.IO.Path]::GetExtension($value).ToLowerInvariant() -ne '.png') { throw "第 $($Row.Sequence) 条的 [$($field.Column)] 必须是存在的 PNG 图片。" } }
        if ($field.Type -in @('smartobjectchoice','groupchoice','childgroupchoice','dependentgroupchoice') -and -not [string]::IsNullOrWhiteSpace($value) -and @($field.Options) -notcontains $value) { throw "第 $($Row.Sequence) 条的 [$($field.Column)] 必须选择：$(@($field.Options) -join '、')。" }
        if ($field.Type -in @('childgroupchoice','dependentgroupchoice')) {
            $parentIndex = -1; for ($p = 0; $p -lt $fields.Count; $p++) { if ($fields[$p].Key -eq $field.ParentField) { $parentIndex = $p; break } }
            if ($parentIndex -lt 0 -or [string]::IsNullOrWhiteSpace((Get-ExternalQueueValue -Row $Row -FieldIndex $parentIndex))) { throw "第 $($Row.Sequence) 条的 [$($field.Column)] 需要先选择其对应型号组。" }
        }
    }
    if ([string]::IsNullOrWhiteSpace($Row.ArtboardName)) { throw "第 $($Row.Sequence) 条记录不完整：[$($script:externalPackage.ArtboardNameColumn)] 为必填。" }
    if ($Row.ArtboardName.Length -gt 180 -or $Row.ArtboardName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or -not $Names.Add($Row.ArtboardName)) { throw "第 $($Row.Sequence) 条的画板命名无效或重复。" }
}

function Set-ActiveTemplateMode {
    param([switch]$PreserveExternalPackage)
    if ($PreserveExternalPackage) { & $script:SetLegacyExternalTemplateMode -PreserveExternalPackage } else { & $script:SetLegacyExternalTemplateMode }
    if ($script:activeTemplateKey -eq 'external' -and -not $PreserveExternalPackage -and $TemplateSelector.SelectedIndex -ge 4) {
        # These are visible workflow shortcuts only. They never select, lock,
        # copy, or replace the PSD or XLSX chosen by the user.
        $script:selectedDirectTemplatePath = ''
        $Headline.Text = $TemplateSelector.SelectedItem.Content + ' · 自由选择 PSD + XLSX'
        $Subtitle.Text = '先选 PSD/PSB 或先选 XLSX 都可以；系统只会校验两者是否属于同一模板，不会自动替你指定信息表。'
        $LayoutHint.Text = '请点击“选择 PSD/PSB 模板”和“选择 XLSX 信息表”。信息表导入后会自动显示该表对应的字段与画板规则。'
        $OutputName.Text = '批量模板总源文件_' + (Get-Date -Format 'yyyyMMdd-HHmm')
        $PickImage.Visibility = 'Collapsed'; $PickImage2.Visibility = 'Collapsed'; $ImportImages.Visibility = 'Collapsed'; $OpenFolder.Visibility = 'Visible'; $RandomTest.Visibility = 'Collapsed'
        [void](Set-WorkbookHint)
    }
    if ($script:activeTemplateKey -eq 'external' -and $null -ne $script:externalPackage -and $script:externalPackage.OutputMode -ne 'individualpsd') {
        $columns = if ($null -ne $script:externalPackage.PSObject.Properties['ArtboardColumns']) { [int]$script:externalPackage.ArtboardColumns } else { 5 }
        $perFile = if ($null -ne $script:externalPackage.PSObject.Properties['ArtboardsPerFile']) { [int]$script:externalPackage.ArtboardsPerFile } else { 20 }
        $LayoutHint.Text = '画板名称严格使用 XLSX 的“' + $script:externalPackage.ArtboardNameColumn + '”；每行 ' + $columns + ' 个，' + $perFile + ' 个画板生成一份 PSB。'
        $Generate.Content = '生成 PSB 源文件'
    }
    $layoutColumns = 5; $defaultPerFile = 20; $showArtboardSelector = $true
    if ($script:activeTemplateKey -eq 'external' -and $null -ne $script:externalPackage) {
        if ($script:externalPackage.OutputMode -eq 'individualpsd') { $showArtboardSelector = $false }
        else {
            $layoutColumns = [int]$script:externalPackage.ArtboardColumns
            $defaultPerFile = [int]$script:externalPackage.ArtboardsPerFile
        }
    }
    Set-ArtboardsPerFileOptions -Columns $layoutColumns -DefaultPerFile $defaultPerFile -Visible:$showArtboardSelector
    Update-ArtboardsPerFileHint
}

function New-ExternalTemplateTaskConfig {
    param([string]$OutputName, $Jobs)
    if ($null -eq $script:externalPackage -or $script:externalPackage.OutputMode -eq 'individualpsd') { return & $script:NewLegacyExternalTaskConfig -OutputName $OutputName -Jobs $Jobs }
    $templatePath = Get-ExternalTemplatePath
    if (-not (Test-Path -LiteralPath $templatePath -PathType Leaf)) { throw '未选择与 XLSX 匹配的 PSD/PSB 模板。请先点击“选择 PSD/PSB 模板”。' }
    $externalOutputFolder = Join-Path (Join-Path $outputFolder '外部模板包') $script:externalPackage.PackageName
    $fields = @($script:externalPackage.Fields | ForEach-Object {
        # Do not serialize empty association arrays for ordinary fields. The
        # runner rightly reserves linkedLayers / linkedDeleteLayers for a
        # groupchoice field, and an explicit [] still counts as a present
        # property after ConvertFrom-Json in Windows PowerShell 5.1.
        $fieldType = ([string]$_.Type).ToLowerInvariant()
        $linkedLayers = @($_.LinkedLayers | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        $linkedDeleteLayers = @($_.LinkedDeleteLayers | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        $fieldConfig = [ordered]@{ key=$_.Key; layer=$_.Layer; type=$_.Type; required=[bool]$_.Required; hideWhenEmpty=[bool]$_.HideWhenEmpty; options=@($_.Options); innerTextLayer=$_.InnerTextLayer; parentField=$_.ParentField; childOrder=@($_.ChildOrder); childGroupSuffix=$_.ChildGroupSuffix }
        if ($fieldType -eq 'groupchoice' -and $linkedLayers.Count -gt 0) { $fieldConfig.linkedLayers = $linkedLayers }
        if ($fieldType -eq 'groupchoice' -and $linkedDeleteLayers.Count -gt 0) { $fieldConfig.linkedDeleteLayers = $linkedDeleteLayers }
        $layerPath = @($_.LayerPath | Where-Object { $null -ne $_ })
        if ($layerPath.Count -gt 0) { $fieldConfig.layerPath = $layerPath }
        $fieldConfig
    })
    $columns = [int]$script:externalPackage.ArtboardColumns
    $maxArtboardsPerFile = Get-SelectedArtboardsPerFile -Columns $columns -DefaultPerFile ([int]$script:externalPackage.ArtboardsPerFile)
    return [ordered]@{ templateMode='externalTemplatePackage'; photoshopExecutable=$photoshopExecutable; photoshopProgId=$photoshopProgId; expectedPhotoshopVersionPrefix=$expectedPhotoshopVersionPrefix; templatePath=$templatePath; outputDirectory=$externalOutputFolder; outputName=$OutputName; columns=$columns; maxArtboardsPerFile=$maxArtboardsPerFile; artboardGapPx=$script:externalPackage.ArtboardGapPx; artboardWidthPx=$script:externalPackage.ArtboardWidthPx; artboardHeightPx=$script:externalPackage.ArtboardHeightPx; layerMap=[ordered]@{ rootGroup=$script:externalPackage.RootGroup; fields=$fields }; jobs=$Jobs }
}
$TemplateSelector.Add_SelectionChanged({ [void](Set-ActiveTemplateMode) })
$ArtboardsPerFileSelector.Add_SelectionChanged({ if (-not $script:isUpdatingArtboardsPerFileSelector -and $null -ne $script:activeTemplateKey) { Update-ArtboardsPerFileHint } })
$PickImage.Add_Click({
    if ($script:activeTemplateKey -eq 'vehicle') { [void](Select-PngForSelectedRow 'Car1Image') }
    elseif ($script:activeTemplateKey -eq 'legacy') { [void](Select-PngForSelectedRow 'VehicleImage') }
    elseif ($script:activeTemplateKey -eq 'external') {
        $firstImageIndex = -1
        if ($null -ne $script:externalPackage) { for ($index = 0; $index -lt @($script:externalPackage.Fields).Count; $index++) { if ($script:externalPackage.Fields[$index].Type -eq 'image') { $firstImageIndex = $index; break } } }
        if ($firstImageIndex -lt 0) { [void][System.Windows.MessageBox]::Show('当前外部模板包没有图片替换字段。','提示','OK','Information'); return }
        [void](Select-PngForSelectedRow (Get-ExternalFieldProperty $firstImageIndex))
    }
})
$SelectDirectTemplate.Add_Click({
    try {
        $dialog = New-Object Microsoft.Win32.OpenFileDialog
        $current = if (-not [string]::IsNullOrWhiteSpace($script:selectedDirectTemplatePath)) { $script:selectedDirectTemplatePath } else { Get-ActiveTemplatePath }
        $dialog.InitialDirectory = if (-not [string]::IsNullOrWhiteSpace($current) -and (Test-Path -LiteralPath (Split-Path -Parent $current) -PathType Container)) { Split-Path -Parent $current } else { Get-DirectTemplatePickerFolder }
        $dialog.Filter = 'Photoshop 模板|*.psd;*.psb'
        $dialog.Title = '直接选择 PSD 或 PSB 模板'
        if ($dialog.ShowDialog() -ne $true) { return }
        if ($TemplateSelector.SelectedIndex -lt 3) { $TemplateSelector.SelectedIndex = 3 }
        Set-DirectTemplatePath -Path $dialog.FileName
        [void](Set-ActiveTemplateMode -PreserveExternalPackage)
    }
    catch { [void][System.Windows.MessageBox]::Show("无法选择模板：$($_.Exception.Message)",'选择失败','OK','Warning') }
})
$PickImage2.Add_Click({ [void](Select-PngForSelectedRow 'Car2Image') })
$AddRow.Add_Click({ [void]$queue.Add((New-QueueRow ($queue.Count+1))) })
$RemoveRow.Add_Click({ $row=$QueueGrid.SelectedItem; if ($null -ne $row) { [void]$queue.Remove($row); Update-Sequence $queue; $QueueGrid.Items.Refresh() } })
$ImportImages.Add_Click({ [void](Import-ImagesIntoQueue) })
$SelectXlsx.Add_Click({
    try {
        $dialog = New-Object Microsoft.Win32.OpenFileDialog
        $dialog.InitialDirectory = $infoFolder
        $dialog.Filter = 'Excel 信息表|*.xlsx'
        $dialog.Title = '选择要导入的 XLSX 信息表（会自动识别模板类型）'
        $selected = $dialog.ShowDialog()
        if ($selected -ne $true) { return }
        Apply-WorkbookSelection -WorkbookPath $dialog.FileName
    }
    catch { [void][System.Windows.MessageBox]::Show("无法选择 XLSX 信息表：$($_.Exception.Message)",'选择失败','OK','Warning') }
})
$ImportXlsx.Add_Click({ [void](Import-XlsxInfoIntoQueue) })
$ManageAssets.Add_Click({
    try { Show-AssetManager }
    catch { [System.Windows.MessageBox]::Show("无法打开素材与文件管理：$($_.Exception.Message)",'打开失败','OK','Warning') }
})
$OpenFolder.Add_Click({ Start-Process -FilePath explorer.exe -ArgumentList (Get-ActiveImageFolder) })
$OpenInfo.Add_Click({ $book=Get-ActiveWorkbook; if (Test-Path -LiteralPath $book) { Start-Process -FilePath $book } else { [System.Windows.MessageBox]::Show('尚未找到 XLSX 信息表。','提示','OK','Warning') } })
$RandomTest.Add_Click({
    if ($queue.Count -eq 0 -and $script:activeTemplateKey -eq 'legacy' -and -not (Import-ImagesIntoQueue)) { return }; if ($queue.Count -eq 0) { [System.Windows.MessageBox]::Show('请先新增一行或导入 XLSX 信息。','提示','OK','Information'); return }
    foreach ($row in $queue) { if ($script:activeTemplateKey -eq 'vehicle') { if ([string]::IsNullOrWhiteSpace($row.Model)) { $row.Model='TEST-'+(Get-Random -Minimum 100000 -Maximum 999999) }; if ([string]::IsNullOrWhiteSpace($row.Year)) { $row.Year=(Get-Random -Minimum 2000 -Maximum 2025).ToString() }; if ([string]::IsNullOrWhiteSpace($row.ArtboardName)) { $row.ArtboardName='测试画板-'+$row.Sequence } } elseif ($script:activeTemplateKey -eq 'size') { if ([string]::IsNullOrWhiteSpace($row.SizeTitle)) { $row.SizeTitle='WIPER SIZE TEST '+$row.Sequence }; if ([string]::IsNullOrWhiteSpace($row.RearWiper1)) { $row.RearWiper1='355mm / 14"' }; if ([string]::IsNullOrWhiteSpace($row.FrontWiper1)) { $row.FrontWiper1='560mm / 22"' }; if ([string]::IsNullOrWhiteSpace($row.FrontWiper2)) { $row.FrontWiper2='660mm / 26"' }; if ([string]::IsNullOrWhiteSpace($row.ArtboardName)) { $row.ArtboardName='尺寸图测试画板-'+$row.Sequence } } else { if ([string]::IsNullOrWhiteSpace($row.Brand)) { $row.Brand=(Get-Random -Minimum 100000 -Maximum 999999).ToString() }; if ([string]::IsNullOrWhiteSpace($row.Model)) { $row.Model=(Get-Random -Minimum 100000 -Maximum 999999).ToString() }; if ([string]::IsNullOrWhiteSpace($row.Year)) { $row.Year=(Get-Random -Minimum 2000 -Maximum 2025).ToString() }; if ([string]::IsNullOrWhiteSpace($row.AdditionalInfo)) { $row.AdditionalInfo=(Get-Random -Minimum 100000 -Maximum 999999).ToString() } } }; $QueueGrid.Items.Refresh()
})
$PauseRun.Add_Click({
    Set-RunPauseState -Paused $true
    $RunStatusText.Text = '已请求暂停：当前画板完成后将安全暂停。'
    $PauseRun.Visibility = 'Collapsed'; $ResumeRun.Visibility = 'Visible'
})
$ResumeRun.Add_Click({
    Set-RunPauseState -Paused $false
    $RunStatusText.Text = '已请求继续生成，正在等待 Photoshop 处理下一项。'
    $PauseRun.Visibility = 'Visible'; $ResumeRun.Visibility = 'Collapsed'
})
$Generate.Add_Click({
    $QueueGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Cell, $true)
    $QueueGrid.CommitEdit([System.Windows.Controls.DataGridEditingUnit]::Row, $true)
    $isVehicle = $script:activeTemplateKey -eq 'vehicle'
    $isSize = $script:activeTemplateKey -eq 'size'
    $isExternal = $script:activeTemplateKey -eq 'external'
    if ($isExternal -and $null -eq $script:externalPackage) { [System.Windows.MessageBox]::Show('请先选择对应的 XLSX 信息表。','提示','OK','Warning'); return }

    $filled = if ($isVehicle) {
        @($queue | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Car1Image) -or -not [string]::IsNullOrWhiteSpace($_.Car2Image) -or -not [string]::IsNullOrWhiteSpace($_.Model) -or -not [string]::IsNullOrWhiteSpace($_.Year) -or -not [string]::IsNullOrWhiteSpace($_.ArtboardName) })
    } elseif ($isSize) {
        @($queue | Where-Object { -not [string]::IsNullOrWhiteSpace($_.SizeTitle) -or -not [string]::IsNullOrWhiteSpace($_.RearWiper1) -or -not [string]::IsNullOrWhiteSpace($_.FrontWiper1) -or -not [string]::IsNullOrWhiteSpace($_.FrontWiper2) -or -not [string]::IsNullOrWhiteSpace($_.ArtboardName) })
    } elseif ($isExternal) {
        @($queue | Where-Object { -not [string]::IsNullOrWhiteSpace($_.External1) -or -not [string]::IsNullOrWhiteSpace($_.External2) -or -not [string]::IsNullOrWhiteSpace($_.External3) -or -not [string]::IsNullOrWhiteSpace($_.External4) -or -not [string]::IsNullOrWhiteSpace($_.External5) -or -not [string]::IsNullOrWhiteSpace($_.External6) -or -not [string]::IsNullOrWhiteSpace($_.External7) -or -not [string]::IsNullOrWhiteSpace($_.External8) -or -not [string]::IsNullOrWhiteSpace($_.ArtboardName) })
    } else {
        @($queue | Where-Object { -not [string]::IsNullOrWhiteSpace($_.VehicleImage) -or -not [string]::IsNullOrWhiteSpace($_.Brand) -or -not [string]::IsNullOrWhiteSpace($_.Model) -or -not [string]::IsNullOrWhiteSpace($_.Year) -or -not [string]::IsNullOrWhiteSpace($_.AdditionalInfo) })
    }
    if ($filled.Count -lt 1) { [System.Windows.MessageBox]::Show('请至少完整填写一条记录。','提示','OK','Warning'); return }

    $names = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($row in $filled) {
        try {
            if ($isVehicle) {
                if ([string]::IsNullOrWhiteSpace($row.Car1Image) -or [string]::IsNullOrWhiteSpace($row.Car2Image) -or [string]::IsNullOrWhiteSpace($row.Model) -or [string]::IsNullOrWhiteSpace($row.Year) -or [string]::IsNullOrWhiteSpace($row.ArtboardName)) { throw "第 $($row.Sequence) 条记录不完整：车1图片、车2图片、型号、年份、画板命名均为必填。" }
                foreach ($imagePath in @($row.Car1Image, $row.Car2Image)) { if (-not (Test-Path -LiteralPath $imagePath -PathType Leaf) -or [System.IO.Path]::GetExtension($imagePath).ToLowerInvariant() -ne '.png') { throw "第 $($row.Sequence) 条的两张图片必须存在且为 PNG。" } }
            } elseif ($isSize) {
                if ([string]::IsNullOrWhiteSpace($row.SizeTitle) -or [string]::IsNullOrWhiteSpace($row.RearWiper1) -or [string]::IsNullOrWhiteSpace($row.FrontWiper1) -or [string]::IsNullOrWhiteSpace($row.FrontWiper2) -or [string]::IsNullOrWhiteSpace($row.ArtboardName)) { throw "第 $($row.Sequence) 条记录不完整：标题、后刮1、前刮1、前刮2、画板命名均为必填。" }
            } elseif ($isExternal) {
                Test-ExternalQueueRow -Row $row -Names $names
                continue
            } else {
                if ([string]::IsNullOrWhiteSpace($row.VehicleImage) -or [string]::IsNullOrWhiteSpace($row.Brand) -or [string]::IsNullOrWhiteSpace($row.Model) -or [string]::IsNullOrWhiteSpace($row.Year)) { throw "第 $($row.Sequence) 条记录不完整。图片、品牌、型号、年份均为必填。" }
                if (-not (Test-Path -LiteralPath $row.VehicleImage -PathType Leaf) -or [System.IO.Path]::GetExtension($row.VehicleImage).ToLowerInvariant() -ne '.png') { throw "第 $($row.Sequence) 条必须使用存在的 PNG 图片。" }
                $row.VehicleFit = $row.VehicleFit.ToLowerInvariant(); if ($row.VehicleFit -notin @('fit','fill','stretch')) { throw "第 $($row.Sequence) 条的图片适配只能填 fit、fill 或 stretch。" }
                continue
            }
            if ($row.ArtboardName.Length -gt 180 -or $row.ArtboardName.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or -not $names.Add($row.ArtboardName)) { throw "第 $($row.Sequence) 条的画板命名无效或重复。" }
        }
        catch { [System.Windows.MessageBox]::Show($_.Exception.Message,'提示','OK','Warning'); return }
    }

    $name = $OutputName.Text.Trim()
    if (-not ($isExternal -and $null -ne $script:externalPackage -and $script:externalPackage.OutputMode -eq 'individualpsd') -and ([string]::IsNullOrWhiteSpace($name) -or $name.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0)) { [System.Windows.MessageBox]::Show('请填写有效的总 PSB 文件名。','提示','OK','Warning'); return }
    if ($isVehicle -and -not (Test-Path -LiteralPath $vehicleTemplatePath -PathType Leaf)) { [System.Windows.MessageBox]::Show("未找到 JH车型模板：$vehicleTemplatePath",'提示','OK','Error'); return }
    if ($isSize -and -not (Test-Path -LiteralPath $sizeTemplatePath -PathType Leaf)) { [System.Windows.MessageBox]::Show("未找到尺寸图模板：$sizeTemplatePath",'提示','OK','Error'); return }
    if (-not $isVehicle -and -not $isSize -and -not $isExternal -and -not (Test-Path -LiteralPath $templatePath -PathType Leaf)) { [System.Windows.MessageBox]::Show("未找到 5P普通款模板：$templatePath",'提示','OK','Error'); return }
    $selectedColumns = 5; $selectedDefaultPerFile = 20
    if ($isExternal -and $null -ne $script:externalPackage -and $script:externalPackage.OutputMode -ne 'individualpsd') {
        $selectedColumns = [int]$script:externalPackage.ArtboardColumns
        $selectedDefaultPerFile = [int]$script:externalPackage.ArtboardsPerFile
    }
    $selectedArtboardsPerFile = Get-SelectedArtboardsPerFile -Columns $selectedColumns -DefaultPerFile $selectedDefaultPerFile

    $jobs = if ($isVehicle) {
        @($filled | ForEach-Object { [ordered]@{ sequence=$_.Sequence; car1Image=$_.Car1Image; car2Image=$_.Car2Image; model=$_.Model; year=$_.Year; artboardName=$_.ArtboardName } })
    } elseif ($isSize) {
        @($filled | ForEach-Object { [ordered]@{ sequence=$_.Sequence; title=$_.SizeTitle; rearWiper1=$_.RearWiper1; frontWiper1=$_.FrontWiper1; frontWiper2=$_.FrontWiper2; artboardName=$_.ArtboardName } })
    } elseif ($isExternal) {
        @($filled | ForEach-Object { Convert-ExternalQueueRowToJob $_ })
    } else {
        @($filled | ForEach-Object { [ordered]@{ vehicleImage=$_.VehicleImage; vehicleFit=$_.VehicleFit; brand=$_.Brand; model=$_.Model; year=$_.Year; additionalInfo=$_.AdditionalInfo } })
    }
    try {
        $config = if ($isVehicle) {
            [ordered]@{ templateMode='twoImageVehicleTemplate'; photoshopExecutable=$photoshopExecutable; photoshopProgId=$photoshopProgId; expectedPhotoshopVersionPrefix=$expectedPhotoshopVersionPrefix; templatePath=$vehicleTemplatePath; outputDirectory=$outputFolder; outputName=$name; columns=$selectedColumns; maxArtboardsPerFile=$selectedArtboardsPerFile; artboardGapPx=100; artboardWidthPx=2048; artboardHeightPx=2048; layerMap=[ordered]@{rootGroup='主图02';car1Layer='车1';car2Layer='车2';modelLayer='型号';yearLayer='年份'}; jobs=$jobs }
        } elseif ($isSize) {
            [ordered]@{ templateMode='sizeTextTemplate'; photoshopExecutable=$photoshopExecutable; photoshopProgId=$photoshopProgId; expectedPhotoshopVersionPrefix=$expectedPhotoshopVersionPrefix; templatePath=$sizeTemplatePath; outputDirectory=$outputFolder; outputName=$name; columns=$selectedColumns; maxArtboardsPerFile=$selectedArtboardsPerFile; artboardGapPx=100; artboardWidthPx=2048; artboardHeightPx=2048; layerMap=[ordered]@{rootGroup='主图03';titleLayer='标题';rearWiperLayer='后刮1';frontWiper1Layer='前刮1';frontWiper2Layer='前刮2'}; jobs=$jobs }
        } elseif ($isExternal) {
            New-ExternalTemplateTaskConfig -OutputName $name -Jobs $jobs
        } else {
            [ordered]@{ photoshopExecutable=$photoshopExecutable; photoshopProgId=$photoshopProgId; expectedPhotoshopVersionPrefix=$expectedPhotoshopVersionPrefix; templatePath=$templatePath; outputDirectory=$outputFolder; outputName=$name; columns=$selectedColumns; maxArtboardsPerFile=$selectedArtboardsPerFile; artboardGapPx=100; artboardWidthPx=2000; artboardHeightPx=2000; layerMap=[ordered]@{rootGroup='主图 2';infoGroup='车型信息';vehicleGroup='车型图';vehicleLayer='车图';brandLayer='TOYOTA ';modelLayer='CR-V';yearLayer='2012-2016';additionalInfoLayer='26”Driver + 16”Passenger + 13” Rear'}; jobs=$jobs }
        }
    }
    catch { [System.Windows.MessageBox]::Show($_.Exception.Message,'提示','OK','Error'); return }

    $runToken = (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + ([guid]::NewGuid().ToString('N').Substring(0,8))
    $progressPath = Join-Path $taskFolder ('画板进度-' + $runToken + '.txt')
    $controlPath = Join-Path $taskFolder ('画板控制-' + $runToken + '.txt')
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText($controlPath, "paused=false`r`n", $utf8Bom)
    [System.IO.File]::WriteAllText($progressPath, "status=等待启动`r`nstage=正在准备 Photoshop 自动化连接`r`ncurrent=0`r`ntotal=$($jobs.Count)`r`nartboardName=`r`nfileName=$name`r`nfileRange=`r`n", $utf8Bom)
    if ($config -is [System.Collections.IDictionary]) {
        $config['progressPath'] = $progressPath; $config['controlPath'] = $controlPath
    } else {
        $config | Add-Member -NotePropertyName progressPath -NotePropertyValue $progressPath -Force
        $config | Add-Member -NotePropertyName controlPath -NotePropertyValue $controlPath -Force
    }
    $taskPath = Join-Path $taskFolder ('画板任务-' + $runToken + '.json')
    [System.IO.File]::WriteAllText($taskPath, ($config | ConvertTo-Json -Depth 9), (New-Object System.Text.UTF8Encoding($true)))
    $activeRunner = if ($isExternal -and $null -ne $script:externalPackage -and $script:externalPackage.OutputMode -eq 'individualpsd') { $individualPsdRunner } else { $runner }
    if (-not (Test-Path -LiteralPath $activeRunner -PathType Leaf)) { [System.Windows.MessageBox]::Show("未找到处理程序：$activeRunner",'启动失败','OK','Error'); return }
    $arguments = '-NoProfile -NoExit -ExecutionPolicy Bypass -File "' + $activeRunner + '" -ConfigPath "' + $taskPath + '"'
    $processInfo = New-Object System.Diagnostics.ProcessStartInfo
    $processInfo.FileName = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"; $processInfo.Arguments = $arguments; $processInfo.WorkingDirectory = $root; $processInfo.UseShellExecute = $true
    try { $runnerProcess = [System.Diagnostics.Process]::Start($processInfo) }
    catch { [System.Windows.MessageBox]::Show("任务文件已生成，但无法启动处理程序：$($_.Exception.Message)",'启动失败','OK','Error'); return }
    if ($activeRunner -eq $runner) {
        Start-RunMonitor -ProgressPath $progressPath -ControlPath $controlPath -RunnerProcess $runnerProcess
    } elseif ($isExternal -and $null -ne $script:externalPackage -and $script:externalPackage.OutputMode -eq 'individualpsd') {
        [System.Windows.MessageBox]::Show("已提交 $($jobs.Count) 条记录。Photoshop 将按每条记录生成电脑端、手机端各 1 份独立 PSD；文件名严格使用 XLSX 填写的两列保存名。`n`n任务文件：$taskPath",'已启动','OK','Information')
    } else {
        $layoutColumns = $selectedColumns; $layoutLimit = $selectedArtboardsPerFile
        $fileCount = [Math]::Ceiling($jobs.Count / [double]$layoutLimit)
        [System.Windows.MessageBox]::Show("已提交 $($jobs.Count) 条记录。每行固定排列 $layoutColumns 个画板；Photoshop 将按每 $layoutLimit 个画板生成 $fileCount 个 PSB 源文件。`n`n任务文件：$taskPath",'已启动','OK','Information')
    }
})
[void](Set-ActiveTemplateMode)
[void]$window.ShowDialog()
