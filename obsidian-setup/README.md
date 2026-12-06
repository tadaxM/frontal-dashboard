# obsidian-setup

`Dropbox\obsidian` 直下へ配置する Claude Code 設定一式。

## 配置手順（黒田君 / 富士通ノートの PowerShell）
```powershell
$src = "<このリポジトリのパス>\obsidian-setup"
$dst = "$env:USERPROFILE\Dropbox\obsidian"
# 既存の CLAUDE.md があればバックアップしてから
if (Test-Path "$dst\CLAUDE.md") { Copy-Item "$dst\CLAUDE.md" "$dst\CLAUDE.md.bak" }
Copy-Item "$src\CLAUDE.md" $dst
New-Item -ItemType Directory -Force "$dst\.claude" | Out-Null
Copy-Item "$src\.claude\settings.json" "$dst\.claude\"
```
Dropbox で同期されるため、片方の PC に置けばもう片方にも反映されます。
