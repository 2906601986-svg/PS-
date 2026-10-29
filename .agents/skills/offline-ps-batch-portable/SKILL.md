---
name: offline-ps-batch-portable
description: Manage, validate, extend, and troubleshoot the portable offline Photoshop batch-replacement project, including new PSD/PSB template and XLSX integration plus new-device Photoshop connection.
---

# 离线 Photoshop 批量替换工程

这是一个项目内置 Skill，位于现有便携项目中，并随同一个项目文件夹移动。它**不会**打包、复制、移动或归档 PSD/PSB 模板、XLSX 表格、PNG 素材、已生成源文件、日志或设备配置。

Skill 只供 Codex 在打开这个项目时复用规则与校验流程；它不是批量替换 App，也不替代 `启动便携版.cmd`、`ReplaceBatch.exe` 或 Photoshop COM 连接。没有 Codex 的设备仍按原有一键 App 流程运行，不依赖 Skill。

适用于：接入新 PSD/PSB 模板、生成或修复对应 XLSX 信息表、诊断批量运行故障、检查已移动的项目文件夹，以及在另一台 Windows 设备上重新连接 Photoshop。不要把它用于无关的 Photoshop 编辑。

## 安全规则

- 现有便携项目文件夹是唯一的素材来源；除非用户明确要求，不创建第二个“便携版”或副本工程。
- 保护 PSD/PSB 与 XLSX 源文件。凡是实际 Photoshop 测试，先使用模板副本和一条测试数据，不能用用户原始模板覆盖测试。
- 所有辅助 PowerShell 文件只能放在本 Skill 的 `scripts/` 内，不能放进便携项目根目录。启动器会扫描根目录脚本，额外 `.ps1` 可能造成“脚本缺失或不唯一”。
- Skill 中不记录密码、验证码、本机授权状态、Photoshop.exe 路径或旧设备绝对路径。
- 外部模板信息表不能转存为 CSV，不能删除其中的内嵌配置行。

## 先做只读校验

遇到项目移动、模板/表格不匹配，或计划批量改模板前，先运行：

```powershell
& ".\.agents\skills\offline-ps-batch-portable\scripts\Test-OfflinePsBatchPackage.ps1"
```

该工具从自身位置自动找到便携项目根目录，只读取结构和 XLSX 内嵌配置，返回通过、警告和失败信息；不复制、修改或删除任何数据。

它校验的是项目内 `素材与成品\05_外部投放模板包` 的成套模板包。对于主界面“自由选择 PSD/PSB 与 XLSX”的任务，它不会扫描任意磁盘位置；应在已选择的真实文件上核对内嵌 manifest、模板名、图片目录和图层路径。

## 根据任务读取资料

| 任务 | 先读 | 后续动作 |
|---|---|---|
| 接入或修复 PSD/PSB 模板与 XLSX | `references/package-contract.md`，再读 `references/template-catalog.md` | 检查真实图层结构；同步更新表格可见列与内嵌 manifest；最后用模板副本跑一条数据。 |
| 排查“找不到图层”、换图或选项显隐 | `references/package-contract.md` | 核对字段类型、精确 `layerPath`、智能对象性质及实际存在的联动图层。 |
| 项目复制/移动到另一台设备 | `references/new-device-setup.md` | 走现有启动器，选择该设备真实的 `Photoshop.exe`；不要沿用旧设备配置 JSON。 |
| 查看已接入模板的能力 | `references/template-catalog.md` | 以表中模板/信息表配对为起点，但始终以 XLSX 内嵌 manifest 为最终依据。 |

## 完成标准

不能因为表格能打开或脚本能解析就宣布接入完成。先完成只读校验，再以副本模板进行有限的真实 Photoshop 测试，确认新输出已保存且可重新打开。报告时要明确区分静态校验和端到端实测。

