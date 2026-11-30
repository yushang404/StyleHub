<div align="center">

# StyleHub 样式中心

**给 Microsoft Word 加一个真正跨文档共用的样式库**

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-lightgrey.svg)](#系统要求)
[![.NET Framework](https://img.shields.io/badge/.NET%20Framework-4.8-512bd4.svg)](#系统要求)
[![Word](https://img.shields.io/badge/Microsoft%20Word-2016%20%7C%202019%20%7C%202021%20%7C%20365-2b579a.svg)](#系统要求)
[![Offline](https://img.shields.io/badge/offline-no%20network%20calls-success.svg)](#设计原则)

</div>

---

## 这是什么

写毕业论文、研究报告或期刊投稿时，格式规范通常是一个独立的 `规范.docx` 或 `.dotx`。
Word 自带样式只能存在于单个文档里，`Normal.dotm` 又不敢乱改——一旦改了，全机器所有文档都跟着变。

StyleHub 是一个 **C# + VSTO（.NET Framework 4.8）** 编写的 Word 原生加载项，
把样式从文档里抽出来，按“场景”组织成独立样式库：

| 能力 | 说明 |
| --- | --- |
| 场景化样式库 | 一个库对应一套规范，例如「长大毕业论文」「SCI 投稿」「实验报告」 |
| 原位取用 | 在 Word「开始」选项卡里直接选库、点卡片即应用，不用来回切窗口 |
| 零污染 | 每个库是独立的 `.dotx` 模板，**绝不修改 `Normal.dotm`** |
| 库间隔离 | 不同库中的同名样式互不覆盖，冲突时自动改名为 `目录标题-长大` |
| 完全离线 | 不联网、不调用任何 API、零外部 NuGet 依赖 |
| 可回退 | 应用样式包在 `UndoRecord` 中，`Ctrl+Z` 一步撤销 |

<div align="center">
  <img src="docs/images/ribbon-gallery.png" alt="Word 开始选项卡中的样式库与原生样式栏" width="880">
  <p><em>「开始」选项卡新增样式库下拉，右侧直接显示当前库的样式（Word 原生样式栏同步）</em></p>
</div>

---

## 它是怎么工作的

StyleHub 不接管 Word 的样式系统，而是复用 Word 自己的机制：

1. **收藏**：用 Word 原生 `OrganizerCopy` 把文档里的样式（含 `BasedOn` 基样式链与
   `NextParagraphStyle`）复制进该场景库的 `.dotx` 模板；
2. **记录**：样式的格式化摘要写入 `%APPDATA%\StyleHub\libraries.json`，用于预览、对比和冲突判断；
3. **应用**：需要用时再 `OrganizerCopy` 回目标文档，并把选区的段落或字符指向该样式；
4. **隔离**：目标文档里已有同名但定义不同的样式时，不覆盖、不弹窗，改写为
   `样式名-库标识`（如 `目录标题-长大`），两边各走各的。

因此它天然兼容 MathType、Zotero、EndNote 等加载项，也不需要用户重新导入任何样式。

---

## 界面

<div align="center">
  <img src="docs/images/library-dropdown.png" alt="样式库下拉与样式组" width="880">
  <p><em>切换样式库后，右侧样式栏立即只显示该库的条目</em></p>
</div>

---

## 系统要求

| 项目 | 要求 |
| --- | --- |
| 操作系统 | Windows 10 / Windows 11（x64） |
| Office | 桌面版 Word 2016 / 2019 / 2021 / Microsoft 365（32 位或 64 位均可） |
| 运行时 | .NET Framework 4.8、VSTO 2010 Runtime（`vstor_redist`） |
| 编译（可选） | Visual Studio 2019/2022 + Office/SharePoint 开发工作负载；或使用仓库内置离线工具链 |

> 不支持 Word 网页版与 Mac 版 Word —— VSTO 是 Windows 桌面 Office 专有技术。

先跑一遍环境自检，缺什么它会直接告诉你：

```powershell
.\scripts\check-env.ps1
```

---

## 编译

```powershell
Set-ExecutionPolicy -Scope Process Bypass   # 仅在当前会话生效
.\scripts\build.ps1 -Configuration Release
```

产物输出到 `dist\`：`StyleHub.dll`、`StyleHub.dll.manifest`、`StyleHub.vsto`。
也可以直接用 Visual Studio 打开 `StyleHub.sln` 生成，按 `F5` 直接调试。

若本机没有 Office 开发工作负载，`build.ps1` 会自动切换到 **离线工具链**：
用仓库内置的 Roslyn 编译器和清单签名工具完成构建，全程不联网、不还原 NuGet 包。

改完代码可以跑一遍策略自检，确认没有引入联网调用、NuGet 依赖或对 `Normal.dotm` 的操作：

```powershell
.\scripts\check-offline.ps1
```

---

## 安装

**先保存并完全关闭所有 Word 窗口**，然后：

```powershell
.\scripts\install.ps1
```

安装是用户级、免管理员的，只做两件事：

- 把产物复制到 `%LOCALAPPDATA%\StyleHub\App`
- 写入注册表 `HKCU\Software\Microsoft\Office\Word\Addins\StyleHub`

它不会改动 `Normal.dotm`、其他加载项，也不会降低宏安全等级。

重新打开 Word，即可看到「样式中心」选项卡和「开始」选项卡里的样式库组。

---

## 使用

1. **选库**：「开始」选项卡 → 样式库下拉 → 选一个场景库（如「长大毕业论文」）。
2. **应用**：右侧样式栏单击卡片，样式即刻套用到当前选区；当前样式会高亮。
3. **收藏**：把光标放到文档里满意的段落上，点「收藏当前样式」，即可存进当前库。
4. **整库同步**：点「同步整库」，把该库全部样式写入当前文档的样式列表，不改正文。
5. **撤销**：应用样式后按 `Ctrl+Z` 单步还原。

更完整的流程见 [docs/USAGE.md](docs/USAGE.md)。

---

## 卸载

```powershell
.\scripts\uninstall.ps1                 # 保留个人样式库数据
.\scripts\uninstall.ps1 -RemoveUserData # 连 %APPDATA%\StyleHub 一并删除
```

卸载只移除本插件的注册表项与程序文件，MathType、Zotero 和 `Normal.dotm` 均不受影响。

---

## 故障排查

功能区没出现、或样式没加载：

```powershell
.\scripts\diagnose.ps1
```

它会检查 `LoadBehavior`、Word 禁用项列表、数据目录完整性，并输出最近的运行日志。
日志文件位于 `%APPDATA%\StyleHub\logs\stylehub.log`。

---

## 设计原则

1. **不碰 `Normal.dotm`** —— 用户机器上的全局模板是别人的地盘。
2. **不静默覆盖** —— 同名样式定义不同时，宁可改名隔离，也不动用户已排版好的内容。
3. **离线优先** —— 文档格式是敏感数据，没有理由为了排版把它发到云端。
4. **可逆** —— 任何写操作都应能被撤销，任何安装都应能被干净卸载。

---

## 仓库结构

```text
StyleHub/
├── StyleHub.sln
├── StyleHub/
│   ├── ThisAddIn.cs / .Designer.cs       # VSTO 入口与加载项生命周期
│   ├── Models/StyleModels.cs             # 样式库 / 样式条目 / 冲突策略
│   ├── Core/
│   │   ├── WordStyleService.cs           # OrganizerCopy、依赖迁移、库隔离、撤销
│   │   ├── StyleLibraryRepository.cs     # JSON 索引 + DOTX 模板持久化
│   │   ├── DotxTemplateHelper.cs         # 离线生成最小化 DOTX
│   │   ├── ComReleaseScope.cs            # COM 对象释放守卫，防 WINWORD 残留
│   │   └── Logger.cs
│   └── UI/
│       ├── StyleHubRibbon.xml / .cs      # RibbonX 定义与回调
│       ├── StyleHubTaskPaneControl.cs    # 右侧任务窗格
│       ├── StyleConflictDialog.cs        # 冲突对比对话框
│       ├── StylePickerDialog.cs          # 提取 / 导入样式
│       ├── LibraryManagerDialog.cs        # 样式库管理
│       └── StylePreviewRenderer.cs       # 真实格式预览卡片渲染
├── scripts/                              # 环境检测 / 编译 / 安装 / 卸载 / 诊断 / 打包
├── tools/
│   ├── VstoBuild/                        # 清单生成与签名工具（自研）
│   └── roslyn/                           # 离线 C# 编译器（MIT）
├── docs/
│   ├── USAGE.md
│   ├── TEST_REPORT_TEMPLATE.md
│   └── images/
└── tests/                                # PowerShell 自动化验收脚本
```

---

## 已知限制

- **RibbonX 无法常驻渲染横向大卡片**：Office RibbonX 不支持 Word 原生样式栏那种页签内横向滚动卡片
  （`showInRibbon` 在 RibbonX 中不生效）。因此「开始」页签采用「库下拉 + 常驻快捷按钮 + 展开式 Gallery」，
  同时把当前库的全部样式同步进 Word 原生样式栏，两者指向同一份数据。
- **仅 Windows 桌面版 Word**：VSTO 不支持 Word 网页版、Mac 版或 WPS。
- **首次安装需要信任本地签名证书**：`install.ps1` 会自动完成，若企业策略拦截需手动确认。

---

## 参与贡献

欢迎提 Issue 和 PR。提交前请确认：

- 保持 `.NET Framework 4.8` + VSTO 技术栈，不引入外部 NuGet 依赖
- 不修改 `Normal.dotm`、不降低宏安全等级、不引入在线 API
- 新增 UI 需兼容空样式库、多文档窗口、只读文档、深浅色主题与高 DPI
- PowerShell 脚本需在 Windows PowerShell 5.1 下可解析

---

## 许可证

[MIT](LICENSE)

内置的 `tools/roslyn/` 来自 Microsoft Roslyn 编译器，遵循其 MIT 许可。

