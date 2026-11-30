# StyleHub V1.1 更新说明与覆盖升级指南

## 一、V1.1 新增与优化内容

1. **一键同步整库到当前文档（不改动正文选区）**
   - 顶部功能区新增 **同步整库** 按钮，侧边栏新增 **同步整库到文档** 按钮，右键菜单新增 **仅同步定义到文档（不改选区）**。
   - 新建论文或报告时可一次将标题 1/2/3、正文、图注、参考文献整套写入 Word 样式窗格。
2. **格式摘要与冲突对比补全**
   - 完整显示**行距规则与数值**（单倍 / 1.5 倍 / 2 倍 / 固定值 / 最小值 / 多倍）、左右缩进、大纲级别、`BasedOn` 基样式与 `NextParagraphStyle` 后续样式。
   - 收藏样式时同步迁移自定义 `NextParagraphStyle` 依赖。
3. **批量导入/同步冲突支持“全部应用此操作”**
   - `StyleConflictDialog` 在批量提取、批量导入及整库同步场景下显示“对本次批量操作中的后续同类冲突执行相同操作”复选框（单次操作仍默认“跳过”，绝不静默覆盖）。
4. **侧边栏分类筛选与右键管理菜单**
   - 新增按分类下拉筛选（自动汇总当前库所有分类标签）。
   - 右键样式列表支持：应用到选区、仅同步定义、设为/取消快捷、修改分类标签、重命名样式（同步更新 `.dotx` 模板与 JSON）、从库中移除。
5. **自动跟随 Word 深色 / 浅色主题 + 高 DPI 适配**
   - 新增 `OfficeThemeHelper`，自动读取 `HKCU\Software\Microsoft\Office\16.0\Common\UI Theme` 与 Windows 深浅模式，适配 Word 深色主题。
6. **样式库共享包导入 / 导出（`.zip`）**
   - 在 **管理样式库** 对话框新增 **导出共享包 (.zip)** 与 **导入共享包 (.zip)**，零依赖打包单库 `library.json + template.dotx`，方便跨电脑迁移与分享。
7. **安全分发打包脚本 `scripts/pack-release.ps1`**
   - 一键输出干净发布包，自动排除 `.build\`（私钥）与 `obj\` 缓存；附加 `-PruneRoslynLanguages` 参数可清理 `tools\roslyn\` 冗余小语种目录瘦身。
8. **严格兼容你本机的离线构建链**
   - 全部 C# 源码已按 **C# 5 语法规范** 编写（无 `nameof`、`?.`、`?? throw`、`$"..."`、只读自动属性），可直接用你本地已验证通过的 `scripts\build.ps1` + `tools\roslyn` 一次编过。

---

## 二、如何升级到 V1.1（保留你本地的 `tools\` 与 `scripts\build.ps1`）

1. 解压 `StyleHub_VSTO_V1.1_Patch.zip`，将其中的 **`StyleHub\` 源码文件夹**、`scripts\pack-release.ps1` 和 `CHANGELOG_V1.1.md` 覆盖复制到你的 StyleHub 仓库根目录。
   > 注意：**不要删除** 仓库原有的 `tools\` 和 `scripts\build.ps1`，本补丁包刻意不包含它们，覆盖复制不会破坏你的离线编译环境。
2. 在 PowerShell 中关闭所有 Word 窗口，执行：
   ```powershell
   Set-ExecutionPolicy -Scope Process Bypass
   .\scripts\build.ps1 -Configuration Release
   .\scripts\install.ps1
   ```
3. 重新打开 Word，即可看到深色主题侧边栏、分类筛选、右键菜单、“同步整库”按钮以及共享包导入导出功能。
4. （可选）清理冗余 Roslyn 语言包并生成干净发布包：
   ```powershell
   .\scripts\pack-release.ps1 -PruneRoslynLanguages
   ```
