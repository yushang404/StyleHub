# 贡献指南

先看 [README](README.md) 和 [使用说明](docs/USAGE.md)，能帮你省掉一半问题。

---

## 报告问题

提 Issue 时请附上：

- Windows 版本、Office 版本与位数（32/64 位）
- `.\scripts\diagnose.ps1` 的完整输出
- `%APPDATA%\StyleHub\logs\stylehub.log` 中出错时间点附近的日志
- 复现步骤：从打开哪个文档、点了哪个按钮开始

请不要在 Issue 里贴 `libraries.json` 的完整内容——里面可能含你的论文样式和文档路径。
只贴相关的那几条样式即可。

---

## 提交代码

### 环境

```powershell
.\scripts\check-env.ps1
.\scripts\build.ps1 -Configuration Release
```

### 硬性约束

以下几条不是风格偏好，是破坏性变更，PR 会被直接退回：

1. 不引入任何外部 NuGet 包或在线服务；必须保持离线可编译。
2. 不修改 `Normal.dotm`、不降低宏安全等级、不改动其他加载项。
3. 不静默覆盖用户文档里已有的同名样式。
4. 所有写入 Word 的操作必须可被单步撤销。

### 代码约定

- 目标框架固定 `.NET Framework 4.8`，语言能力按 `build.ps1` 使用的离线编译器为准（C# 7.3）。
- COM 对象必须通过 `ComReleaseScope` 释放，避免 `WINWORD.EXE` 残留。
- PowerShell 脚本要能在 **Windows PowerShell 5.1** 下正常解析，不要用 PS7 专有语法。
- 中文注释保留现状，不要整篇改动。

---

## 提交信息

```text
feat(ribbon): 支持在开始选项卡切换样式库
fix(core): 避免同名样式覆盖文档原有定义
docs: 补充库隔离命名规则
```

类型用 `feat` / `fix` / `docs` / `refactor` / `test` / `build`，说明用中文或英文均可，保持一致即可。

---

## 验证

改完至少跑一遍：

```powershell
.\scripts\build.ps1 -Configuration Release
.\scripts\diagnose.ps1
```

涉及 UI 或样式写入的改动，请附一张实际 Word 界面截图，说明操作路径。
仅通过编译不算完成验证。
