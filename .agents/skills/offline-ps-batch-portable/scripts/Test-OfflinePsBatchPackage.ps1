[CmdletBinding()]
param([string]$PackageRoot = (Join-Path $PSScriptRoot '..\..\..\..'), [switch]$Json)
$ErrorActionPreference = 'Stop'
$root = [IO.Path]::GetFullPath($PackageRoot)
$issues = @()
$core = @('启动便携版.cmd','START_HERE.bat','portable_launcher.ps1','启动便携版.ps1','启动画板批量替换.ps1','运行PS画板批量替换.ps1','运行独立PSD批量替换.ps1')
if(-not (Test-Path -LiteralPath $root -PathType Container)){ $issues += [pscustomobject]@{Level='Error';Scope='root';Message='项目根目录不存在'} }
foreach($f in $core){ if(-not (Test-Path -LiteralPath (Join-Path $root $f) -PathType Leaf)){ $issues += [pscustomobject]@{Level='Error';Scope='core';Message="缺少 $f"} } }
$external = Join-Path $root '素材与成品\05_外部投放模板包'
foreach($d in @('01_模板','02_信息表','03_替换图')){ if(-not (Test-Path -LiteralPath (Join-Path $external $d) -PathType Container)){ $issues += [pscustomobject]@{Level='Error';Scope='external';Message="缺少外部模板目录 $d"} } }
if(Test-Path -LiteralPath (Join-Path $external '02_信息表') -PathType Container){
  $tables=@(Get-ChildItem -LiteralPath (Join-Path $external '02_信息表') -Filter '*.xlsx' -File)
  if($tables.Count -eq 0){ $issues += [pscustomobject]@{Level='Warning';Scope='external';Message='未发现 XLSX 信息表'} }
}
$status=if(@($issues|Where-Object Level -eq 'Error').Count){'FAIL'}elseif(@($issues|Where-Object Level -eq 'Warning').Count){'WARN'}else{'PASS'}
$report=[pscustomobject]@{Status=$status;PackageRoot=$root;Issues=@($issues)}
if($Json){$report|ConvertTo-Json -Depth 5}else{Write-Host "[$status] $root";$issues|Format-Table -AutoSize}
if($status -eq 'FAIL'){exit 1}