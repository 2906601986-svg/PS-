[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)]
    [string]$ConfigPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Resolve-LocalPath {
    param([string]$Path, [string]$BaseDirectory)
    if ([System.IO.Path]::IsPathRooted($Path)) { return [System.IO.Path]::GetFullPath($Path) }
    return [System.IO.Path]::GetFullPath((Join-Path $BaseDirectory $Path))
}
function Require-Text {
    param($Object, [string]$Name, [string]$Context)
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or [string]::IsNullOrWhiteSpace([string]$property.Value)) { throw "$Context 缺少必填字段：$Name" }
    return ([string]$property.Value).Trim()
}
function Optional-Text {
    param($Object, [string]$Name)
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return '' }
    return ([string]$property.Value).Trim()
}
function ConvertTo-PsdStem {
    param([string]$Value, [string]$Context)
    $name = $Value.Trim()
    if ([string]::IsNullOrWhiteSpace($name)) { throw "$Context 缺少保存文件名。" }
    if ($name.Contains('\') -or $name.Contains('/')) { throw "$Context 的保存文件名不能包含文件夹路径。" }
    $extension = [System.IO.Path]::GetExtension($name)
    if (-not [string]::IsNullOrWhiteSpace($extension)) {
        if ($extension -ine '.psd') { throw "$Context 的保存文件名只能省略扩展名，或使用 .psd。" }
        $name = [System.IO.Path]::GetFileNameWithoutExtension($name)
    }
    if ([string]::IsNullOrWhiteSpace($name) -or $name.Length -gt 180 -or $name.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0 -or $name -in @('.','..')) { throw "$Context 的保存文件名无效。" }
    return $name
}
function Connect-Photoshop {
    param([string]$ExecutablePath, [string]$ProgId, [string]$ExpectedVersionPrefix)
    if (-not (Test-Path -LiteralPath $ExecutablePath -PathType Leaf)) { throw "未找到 Photoshop 程序：$ExecutablePath" }
    $application = $null
    try { $application = [Runtime.InteropServices.Marshal]::GetActiveObject($ProgId) } catch { }
    if ($null -eq $application) {
        try { $application = New-Object -ComObject $ProgId }
        catch { throw "无法连接 Photoshop 自动化接口 [$ProgId]。请确认已安装 Adobe Photoshop。详情：$($_.Exception.Message)" }
    }
    if ($null -eq $application) { throw "Photoshop 未提供自动化接口 [$ProgId]。" }
    try { $application.Visible = $true } catch { }
    $version = ''
    $deadline = (Get-Date).AddSeconds(8)
    do {
        try { $version = [string]$application.Version } catch { $version = '' }
        if (-not [string]::IsNullOrWhiteSpace($version)) { break }
        Start-Sleep -Milliseconds 500
    } while ((Get-Date) -lt $deadline)
    if (-not [string]::IsNullOrWhiteSpace($ExpectedVersionPrefix) -and -not [string]::IsNullOrWhiteSpace($version) -and -not $version.StartsWith($ExpectedVersionPrefix, [System.StringComparison]::Ordinal)) { throw "已连接的 Photoshop 版本为 $version，不是要求的 $ExpectedVersionPrefix*。请关闭其他版本后重试。" }
    return $application
}
function Test-SourceTemplatesNotOpen {
    param($Application, [string[]]$TemplatePaths)
    for ($index = 1; $index -le $Application.Documents.Count; $index++) {
        $document = $Application.Documents.Item($index)
        try {
            $openPath = [System.IO.Path]::GetFullPath([string]$document.FullName)
            foreach ($templatePath in $TemplatePaths) {
                if ([string]::Equals($openPath, $templatePath, [System.StringComparison]::OrdinalIgnoreCase)) { throw "模板正在 Photoshop 中打开：$templatePath。请先保存并关闭该模板，再重新提交，确保输出来自磁盘源文件。" }
            }
        }
        catch [System.Management.Automation.RuntimeException] { throw }
        catch { }
    }
}

$configFile = Resolve-Path -LiteralPath $ConfigPath -ErrorAction Stop
$baseDirectory = Split-Path -Parent $configFile.Path
$config = Get-Content -LiteralPath $configFile.Path -Raw -Encoding UTF8 | ConvertFrom-Json
if ((Require-Text $config 'templateMode' '配置文件') -ne 'externalIndividualPsd') { throw '此处理程序仅支持 externalIndividualPsd 独立 PSD 任务。' }
$photoshopExecutable = Resolve-LocalPath (Require-Text $config 'photoshopExecutable' '配置文件') $baseDirectory
$photoshopProgId = Optional-Text $config 'photoshopProgId'; if ([string]::IsNullOrWhiteSpace($photoshopProgId)) { $photoshopProgId = 'Photoshop.Application.190' }
$expectedVersion = Optional-Text $config 'expectedPhotoshopVersionPrefix'
$outputDirectory = Resolve-LocalPath (Require-Text $config 'outputDirectory' '配置文件') $baseDirectory

$rawFields = @($config.fields)
if ($rawFields.Count -lt 1 -or $rawFields.Count -gt 5) { throw '独立 PSD 任务需要 1 到 5 个字段。' }
$fieldKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$fields = @()
foreach ($field in $rawFields) {
    $key = Require-Text $field 'key' '独立 PSD 字段'
    $type = (Require-Text $field 'type' '独立 PSD 字段').ToLowerInvariant()
    $layer = Optional-Text $field 'layer'
    $requiredText = Optional-Text $field 'required'
    if ($key -notmatch '^[A-Za-z][A-Za-z0-9_]{0,31}$' -or -not $fieldKeys.Add($key)) { throw "独立 PSD 字段 key 无效或重复：$key" }
    if ($type -notin @('image','text','outputname')) { throw "独立 PSD 字段 [$key] 的 type 无效。" }
    if ($type -in @('image','text') -and [string]::IsNullOrWhiteSpace($layer)) { throw "独立 PSD 字段 [$key] 缺少目标图层。" }
    $fields += [ordered]@{ key=$key; type=$type; layer=$layer; required=(-not ($requiredText.ToLowerInvariant() -in @('false','0','no'))) }
}

$rawTemplates = @($config.templates)
if ($rawTemplates.Count -ne 2) { throw '独立 PSD 任务必须包含电脑端、手机端共 2 个输出模板。' }
$templateKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$templates = @()
foreach ($template in $rawTemplates) {
    $key = Require-Text $template 'key' '独立 PSD 输出模板'
    $displayName = Optional-Text $template 'displayName'; if ([string]::IsNullOrWhiteSpace($displayName)) { $displayName = $key }
    $templatePath = Resolve-LocalPath (Require-Text $template 'templatePath' "独立 PSD 输出模板 [$key]") $baseDirectory
    $rootGroup = Optional-Text $template 'rootGroup'
    $outputNameSource = Require-Text $template 'outputNameSource' "独立 PSD 输出模板 [$key]"
    if ($key -notmatch '^[A-Za-z][A-Za-z0-9_]{0,31}$' -or -not $templateKeys.Add($key)) { throw "独立 PSD 输出模板 key 无效或重复：$key" }
    if (-not (Test-Path -LiteralPath $templatePath -PathType Leaf)) { throw "未找到独立 PSD 模板 [$displayName]：$templatePath" }
    if ([System.IO.Path]::GetExtension($templatePath).ToLowerInvariant() -notin @('.psd','.psb')) { throw "独立 PSD 模板 [$displayName] 必须是 PSD 或 PSB。" }
    if ($outputNameSource -ne 'artboardName' -and -not @($fields | Where-Object { $_.key -eq $outputNameSource -and $_.type -eq 'outputname' }).Count) { throw "独立 PSD 输出模板 [$displayName] 的 outputNameSource 无效。" }
    $templates += [ordered]@{ key=$key; displayName=$displayName; templatePath=$templatePath.Replace('\','/'); rootGroup=$rootGroup; outputNameSource=$outputNameSource }
}

$rawJobs = @($config.jobs)
if ($rawJobs.Count -lt 1) { throw '配置文件至少需要一条任务。' }
$plannedOutputPaths = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$preparedJobs = @()
for ($index = 0; $index -lt $rawJobs.Count; $index++) {
    $job = $rawJobs[$index]
    $context = "第 $($index + 1) 条任务"
    $sequenceText = Optional-Text $job 'sequence'; $sequence = if ([string]::IsNullOrWhiteSpace($sequenceText)) { $index + 1 } else { [int]$sequenceText }
    if ($sequence -lt 1) { throw "$context 的 sequence 必须为正整数。" }
    $valuesProperty = $job.PSObject.Properties['values']; if ($null -eq $valuesProperty -or $null -eq $valuesProperty.Value) { throw "$context 缺少 values。" }
    $values = [ordered]@{}
    foreach ($field in $fields) {
        $value = Optional-Text $valuesProperty.Value $field.key
        if ($field.required -and [string]::IsNullOrWhiteSpace($value)) { throw "$context 的字段 [$($field.key)] 为必填。" }
        if ($field.type -eq 'image' -and -not [string]::IsNullOrWhiteSpace($value)) {
            $imagePath = Resolve-LocalPath $value $baseDirectory
            if (-not (Test-Path -LiteralPath $imagePath -PathType Leaf)) { throw "$context 未找到 PNG 图片：$imagePath" }
            if ([System.IO.Path]::GetExtension($imagePath) -ine '.png') { throw "$context 的图片字段 [$($field.key)] 必须是 PNG。" }
            $value = $imagePath.Replace('\','/')
        }
        if ($field.type -eq 'outputname' -and -not [string]::IsNullOrWhiteSpace($value)) { $value = ConvertTo-PsdStem -Value $value -Context "$context 的字段 [$($field.key)]" }
        $values[$field.key] = $value
    }
    $desktopName = ConvertTo-PsdStem -Value (Require-Text $job 'artboardName' $context) -Context "$context 的电脑端保存文件名"
    $outputNames = [ordered]@{}
    foreach ($template in $templates) {
        $stem = if ($template.outputNameSource -eq 'artboardName') { $desktopName } else { [string]$values[$template.outputNameSource] }
        $stem = ConvertTo-PsdStem -Value $stem -Context "$context 的 $($template.displayName) 保存文件名"
        $targetPath = [System.IO.Path]::GetFullPath((Join-Path $outputDirectory ($stem + '.psd')))
        if (-not $plannedOutputPaths.Add($targetPath)) { throw "$context 的输出文件名与其它输出重复：$($stem).psd" }
        if (Test-Path -LiteralPath $targetPath -PathType Leaf) { throw "$context 的输出文件已存在，为避免覆盖已停止：$targetPath" }
        $outputNames[$template.key] = $stem
    }
    $preparedJobs += [ordered]@{ sequence=$sequence; artboardName=$desktopName; values=$values; outputNames=$outputNames }
}

New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
$logDirectory = Join-Path $baseDirectory '运行日志'; New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null
$startedAt = Get-Date
$payload = [ordered]@{ outputDirectory=$outputDirectory.Replace('\','/'); fields=$fields; templates=$templates; jobs=$preparedJobs }
$payloadJson = $payload | ConvertTo-Json -Depth 12 -Compress
$javaScript = @"
(function () {
    var payload = $payloadJson;
    var stage = '初始化';
    var previousDialogs = app.displayDialogs;
    function cTID(value) { return charIDToTypeID(value); }
    function sTID(value) { return stringIDToTypeID(value); }
    function findLayerByName(container, name) {
        for (var i = 0; i < container.layers.length; i++) {
            var layer = container.layers[i];
            if (layer.name === name) return layer;
            if (layer.typename === 'LayerSet') {
                var child = findLayerByName(layer, name);
                if (child !== null) return child;
            }
        }
        return null;
    }
    function getRoot(document, name) {
        if (name === null || name === undefined || String(name) === '') return document;
        try { return document.layerSets.getByName(name); }
        catch (error) { throw new Error('找不到模板组：' + name); }
    }
    function replaceSmartObjectContents(document, targetLayer, sourcePath) {
        app.activeDocument = document;
        document.activeLayer = targetLayer;
        var descriptor = new ActionDescriptor();
        descriptor.putPath(cTID('null'), new File(sourcePath));
        executeAction(sTID('placedLayerReplaceContents'), descriptor, DialogModes.NO);
    }
    function savePsdCopy(document, outputPath) {
        var outputFile = new File(outputPath);
        if (outputFile.exists) throw new Error('输出文件已存在，已停止以避免覆盖：' + outputPath);
        var options = new PhotoshopSaveOptions();
        options.layers = true;
        options.embedColorProfile = true;
        app.activeDocument = document;
        document.saveAs(outputFile, options, true, Extension.LOWERCASE);
        if (!outputFile.exists) throw new Error('PSD 保存后未找到输出文件：' + outputPath);
    }
    try {
        app.displayDialogs = DialogModes.NO;
        var saved = [];
        for (var jobIndex = 0; jobIndex < payload.jobs.length; jobIndex++) {
            var job = payload.jobs[jobIndex];
            for (var templateIndex = 0; templateIndex < payload.templates.length; templateIndex++) {
                var template = payload.templates[templateIndex];
                var document = null;
                try {
                    stage = '打开' + template.displayName + '模板 / 第' + job.sequence + '条';
                    document = app.open(new File(template.templatePath));
                    var root = getRoot(document, template.rootGroup);
                    for (var fieldIndex = 0; fieldIndex < payload.fields.length; fieldIndex++) {
                        var field = payload.fields[fieldIndex];
                        if (field.type === 'outputname') continue;
                        var targetLayer = findLayerByName(root, field.layer);
                        if (targetLayer === null) throw new Error('找不到图层 [' + field.layer + ']。');
                        var value = job.values[field.key];
                        if (field.type === 'text') {
                            if (targetLayer.kind !== LayerKind.TEXT) throw new Error('图层 [' + field.layer + '] 不是文字图层。');
                            targetLayer.textItem.contents = value;
                        } else if (field.type === 'image') {
                            if (targetLayer.kind !== LayerKind.SMARTOBJECT) throw new Error('图层 [' + field.layer + '] 不是智能对象，已停止以保留图层性质。');
                            if (value === null || value === undefined || value === '') { if (field.required !== false) throw new Error('图片字段 [' + field.key + '] 为空。'); }
                            else { stage = '替换' + template.displayName + '车图 / 第' + job.sequence + '条'; replaceSmartObjectContents(document, targetLayer, value); }
                        }
                    }
                    var outputPath = payload.outputDirectory + '/' + job.outputNames[template.key] + '.psd';
                    stage = '保存' + template.displayName + ' PSD / 第' + job.sequence + '条';
                    savePsdCopy(document, outputPath);
                    saved.push(outputPath);
                } finally {
                    if (document !== null) { try { document.close(SaveOptions.DONOTSAVECHANGES); } catch (ignoreCloseError) {} }
                }
            }
        }
        return 'SAVED|' + saved.length + '|' + saved.join(';');
    } catch (error) {
        throw new Error('失败步骤：' + stage + '；详情：' + error.message + '；行号：' + error.line);
    } finally {
        app.displayDialogs = previousDialogs;
    }
}())
"@

$application = $null
try {
    $application = Connect-Photoshop -ExecutablePath $photoshopExecutable -ProgId $photoshopProgId -ExpectedVersionPrefix $expectedVersion
    Test-SourceTemplatesNotOpen -Application $application -TemplatePaths @($templates | ForEach-Object { $_.templatePath.Replace('/','\') })
    $result = $null; $busyDeadline = (Get-Date).AddSeconds(90)
    do {
        try { $result = [string]$application.DoJavaScript($javaScript); break }
        catch { if ($_.Exception.HResult -ne -2147417846 -or (Get-Date) -ge $busyDeadline) { throw }; Start-Sleep -Seconds 1 }
    } while ($true)
    if ($result -notlike 'SAVED|*') { throw "未确认保存成功：$result" }
    $expectedCount = $preparedJobs.Count * $templates.Count
    foreach ($targetPath in $plannedOutputPaths) { if (-not (Test-Path -LiteralPath $targetPath -PathType Leaf)) { throw "未确认输出文件：$targetPath" } }
    $logPath = Join-Path $logDirectory ('independent-psd-' + $startedAt.ToString('yyyyMMdd-HHmmss') + '.json')
    [pscustomobject]@{ startedAt=$startedAt.ToString('o'); completedAt=(Get-Date).ToString('o'); templateMode='externalIndividualPsd'; outputDirectory=$outputDirectory; outputCount=$expectedCount; outputs=@($plannedOutputPaths); result=$result } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $logPath -Encoding UTF8
    Write-Host "已保存 $expectedCount 份独立 PSD 源文件：$outputDirectory" -ForegroundColor Green
    Write-Host "运行日志：$logPath" -ForegroundColor Cyan
}
finally {
    if ($null -ne $application) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($application) } catch {} }
}
