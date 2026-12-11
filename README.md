# FormatKeeper · 表格预设

**把调好的表格格式存下来，下次一键套用。** WPS 表格加载项，纯本地运行。

[![Download](https://img.shields.io/badge/download-latest-2ea44f?style=for-the-badge)](https://github.com/xxvssanvzyy/FormatKeeper/releases/latest)
![Platform](https://img.shields.io/badge/WPS-表格%20%2F%20Windows-0078d4)
![License](https://img.shields.io/badge/license-MIT-blue)

---

## 这是什么

做表格最烦的不是填数据，是每换一张表都要重新调一遍字体、行高、列宽、对齐。

这个工具把一整套格式存成**预设**：选中单元格，点一下「一键应用此预设」，格式就套上去了。常用的那套还可以设为默认，点一下「预设」按钮直接生效，连选都不用选。

预设能导出成 JSON 发给同事，对方导入后就是一模一样的格式，不用再口头描述"标题行用宋体 12 号加粗居中，行高 26"。

## 下载安装

1. 点上方绿色按钮，或到 [Releases](https://github.com/xxvssanvzyy/FormatKeeper/releases/latest) 下载 `FormatKeeper-x.x.x-setup.exe`
2. 双击运行，安装程序会检查 WPS 环境并注册加载项
3. 打开 WPS 表格，功能区出现「预设」按钮

> **Windows 提示"未知发布者"是正常的**：本软件没有购买代码签名证书。点「更多信息 → 仍要运行」即可。

系统要求：Windows + WPS 表格（x86 / x64 均可，安装包自带两个架构的桥接模块）。

## 三步用起来

1. **做一套预设** —— 打开「格式预设设置」，点「新建」，在 WPS 的「格式 → 高级」里调好字体、行高、列宽，回来点「保存预设」
2. **或者直接抓现成的** —— 在一张已经调好格式的表上点「读取当前表格格式」，直接把现有格式存成预设
3. **用起来** —— 选中要套用的单元格，点「一键应用此预设」；或把它设为默认，之后点功能区「预设」按钮即可

## 预设里存了什么

| 字段 | 范围 |
|---|---|
| 字体名称 | 任意已安装字体 |
| 字号 | 1 ~ 409 |
| 行高 | 0 ~ 409，支持逐行设置（最多 2000 行） |
| 列宽 | 0 ~ 255，支持逐列设置（最多 512 列） |
| 水平 / 垂直对齐 | 标准对齐方式全集 |
| 加粗、自动换行 | 开 / 关 |
| 空白行清理 | 可选的孤立行、连续空行删除 |

逐行行高和逐列列宽是这个工具和"格式刷"最大的区别——表头、正文、汇总行可以各自一套行高，一次套完。

## 预设管理

- **最多保存 200 套**，至少保留一套
- **设为默认预设**：点功能区「预设」按钮时直接使用这套
- **导入 / 导出 JSON**：导出的文件发给同事，对方导入即可复用（导入是追加，不会覆盖已有预设）
- **自动备份**：每次保存前的版本留在 `presets.json.bak`，改坏了能捞回来

## 关于撤销，这里花了最多功夫

这是整个项目最难的部分，值得单独说。

**问题**：WPS 和 Excel 在外部程序通过自动化接口写入单元格时，会**清空 Ctrl+Z 的撤销栈**。也就是说，插件套完格式，用户按 Ctrl+Z 什么都不会发生——这在日常使用中非常难受，一次误操作就得手动改回来。

**做法分两层**：

1. **托管层快照**：插件在动手之前，先把自己"即将修改的每一个属性"完整记录一份（`src/Undo.cs`），撤销时逐项还原。快照有体积上限，超限会明确报错而不是静默失败。
2. **原生撤销桥接**：光有快照还不够——用户按的是 Ctrl+Z，走的是 WPS 自己的撤销栈。所以项目里有一个 `native/PresetUndoBridge.il`，**手写 IL** 编译成 `.xll` 原生加载项，把 WPS 的原生撤销入口映射到同一套托管撤销逻辑上。

结果是：套用预设后按 Ctrl+Z，撤的就是这一步，和点工具栏的撤销按钮效果完全一致。x86 和 x64 各编译一份，两个架构都覆盖。

## 源码与构建

**不需要 Visual Studio，也不需要装任何 SDK。** 构建脚本直接调用 Windows 自带的 .NET Framework 编译器：

```
powershell -ExecutionPolicy Bypass -File build.ps1
```

产物在 `dist/`：`FormatPresets.dll`（加载项）、两个架构的 `PresetUndoBridge.*.xll`、`Setup.exe`（安装程序，把前两者作为资源打包进去）。

| 路径 | 说明 |
|---|---|
| `src/Addin.cs` | WPS 加载项入口，功能区按钮 |
| `src/Core.cs` | 预设数据模型、校验、序列化 |
| `src/Panel.cs` | 设置面板（预设增删改、导入导出） |
| `src/Undo.cs` | 撤销快照与还原 |
| `src/Floating.cs` | 浮动提示与状态显示 |
| `src/Installer.cs` | 安装 / 卸载逻辑 |
| `native/NativeUndo.cs` | 原生撤销桥接的托管侧 |
| `native/PresetUndoBridge.il` | 手写 IL，编译为 `.xll` |
| `tests/Tests.cs` | 回归测试（含四个 HostProbe） |

跑测试：`powershell -ExecutionPolicy Bypass -File test.ps1`

## 已知限制

- 只支持 WPS 表格，不保证在 Microsoft Excel 下可用（两者自动化接口有差异）
- 撤销是**单层**的：连续套用两次预设，只能撤回最近一次
- 依赖 WPS 的 COM 自动化接口，WPS 以管理员权限运行时，普通权限的插件可能读不到
- 逐行行高 / 逐列列宽有数量上限（2000 行 / 512 列），超出部分不处理

## 许可

MIT License，详见 [LICENSE](LICENSE)。
