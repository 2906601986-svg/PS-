# Reusable package manifest

This repository intentionally tracks the reusable text layer of the Photoshop batch project.

Tracked:
- startup and batch PowerShell/CMD scripts
- the project-local offline Photoshop Skill
- usage, template-contract, device-setup, and template-catalog references
- XLSX information tables (small binary tables may be added in the next commit)

Excluded:
- generated source files under 素材与成品/04_替换完成源文件
- 运行记录, 备份, and device-specific JSON configuration
- large PSD/PSB templates and PNG material pools

The local portable project remains the source of truth for large assets.
# WOW-AM templates added 2026-11-06

- `template_manifests/wow-am尺寸信息模板.json`: two text variables (`尺寸`, `包装尺寸`) and independent `-1` / `-2` size selections after selecting 0043, 0036, or 0011.
- `template_manifests/wow-am白底模板.json`: text variable `尺寸` and the same independent wiper selection model.
- Source PSB/PSD files, generated XLSX files, generated PSB files, logs, and replacement assets are intentionally excluded from this repository.

