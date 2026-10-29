# Photoshop 批量替换工程

这是当前离线 Photoshop 批量替换工程的可复用源码与规则仓库。

## 包含内容

- PowerShell/CMD 启动与批量替换脚本
- Codex Skill：`.agents/skills/offline-ps-batch-portable`
- 模板接入说明、使用说明与校验工具
- 表格和素材目录的占位说明

## 不上传的内容

- `素材与成品/04_替换完成源文件/` 下的已生成 PSD/PSB 成品
- `运行记录/`、`备份/`、本机 Photoshop 连接配置和旧设备绝对路径缓存
- 大型 PSD/PSB 模板和 PNG 素材库暂不纳入普通 Git 提交；这些文件应保留在本地资料包，或在需要时使用 Git LFS/发行包单独管理

GitHub 仓库保存的是可复用的脚本、规则和说明；原始模板、表格、图片与成品仍以本地便携项目为准。

## 使用

1. 下载仓库源码并放入现有便携项目对应位置，或直接在 Codex 中打开包含 Skill 的项目。
2. 在目标设备运行 `启动便携版.cmd`。
3. 首次连接时选择该设备实际的 `Photoshop.exe`，不要沿用旧设备配置。
4. 先用一条数据和模板副本进行测试，再批量运行。

仓库为私有仓库，后续新增模板时请同步更新对应 XLSX 的内嵌 `OfflinePsTemplatePackageV1` 配置。
