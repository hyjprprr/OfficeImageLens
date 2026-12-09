# Office 图片放大镜插件（Picture Lens）

一个同时挂在 **Word / Excel / PowerPoint 桌面版**上的 COM 加载项。选中图片后，图片右上角浮出一个与 Office「布局选项」按钮同风格的放大镜；点开后弹出图片看板，支持旋转、缩放、平移。

---

## 兼容性（Office 版本）

> 结论先说：**Word / Excel / PowerPoint 桌面版 2010 及以上**（含 2013、2016、2019、2021、2024 与 Microsoft 365），32 位 / 64 位均可；个别 Excel 新特性只在新版上生效，见下表。

| 组件 | 支持版本 | 说明 |
|---|---|---|
| Word | 2010 及以上、Microsoft 365 桌面版 | 嵌入型（InlineShape）与浮动型（Shape）图片；取图经剪贴板 |
| Excel | 2010 及以上、Microsoft 365 桌面版 | 浮动图片（Shape）；`.xlsx` / `.xlsm` 优先走 OpenXML 原图提取，失败回退剪贴板 |
| PowerPoint | 2010 及以上、Microsoft 365 桌面版 | 选中的 Shape 图片；取图经剪贴板 |
| Excel「置于单元格中」图片 | **Microsoft 365 / Excel 2024** | 微软官方标注的适用范围。Excel 2019 及更早版本没有该功能，检测分支不会触发；Excel 2021 未列入官方适用范围，不作保证 |

**为什么能跨版本**：插件实现的是 Office 官方 `Extensibility.IDTExtensibility2`，COM 调用全部用 `dynamic` 后期绑定，不携带任何版本的 PIA；程序集以 AnyCPU 编译，注册项使用版本无关的 `HKCU\Software\Microsoft\Office\<App>\Addins`。因此各版本、32/64 位共用同一份 DLL 和同一套安装脚本。

**其他边界**：

- 需要 Windows 7 及以上、.NET Framework 4.x；编译依赖随 Office 安装的 `Extensibility.dll`（见 1.1）。
- 仅支持 **Windows 桌面版 Office**。Web 版、Mac 版、WPS，以及 Office 2007 及更早版本不在支持范围内。
- 原图提取依赖 `.xlsx` / `.xlsm` 的 OpenXML 包结构；老式二进制文档（`.doc` / `.xls` / `.ppt`）会回退到剪贴板缩略图，可能带白边或受显示尺寸限制。
- 放大镜图标是仿 Office「布局选项」按钮绘制的；在带该按钮的版本上视觉一致，在更老的版本上照常显示，只是没有"同款"按钮可对比。

> 本表依据代码依赖（后期绑定 COM、OpenXML / richValue 结构）与微软官方功能适用版本整理，并非逐版本实机回归的结论。新版 Office 若改动图片数据结构，原图提取会先回退到剪贴板。

---

## 下载与版本

- 仓库地址：<https://github.com/hyjprprr/OfficeImageLens>
- 最新发布：[v0.0.1](https://github.com/hyjprprr/OfficeImageLens/releases/tag/v0.0.1) —— 首个发布版本，包含编译好的 `OfficeImageLens.dll`、安装/卸载脚本、源码与本文档。
  - 发布包名：`OfficeImageLens-v0.0.1.zip`，直接下载解压后按「二、安装」操作即可，无需自己编译。
- 克隆源码：`git clone https://github.com/hyjprprr/OfficeImageLens.git`
  - 注意：仓库按 `.gitignore` 规则**不跟踪 `*.dll`**，克隆后需先运行 `build.bat` 生成 DLL，或直接下载上面的 release 包。

| 版本 | 内容 |
|---|---|
| v0.0.1 | 首版：Word / Excel / PowerPoint 图片放大镜与看板；Excel OpenXML 原图提取（含单元格图片，限 Microsoft 365 / Excel 2024）。 |

---

## 目录结构

```
OfficeImageLens/
├── build.bat                  编译脚本（输出 OfficeImageLens.dll）
├── install-user.reg           用户级 COM 注册（推荐，免管理员）
├── uninstall-user.reg         卸载用户级注册
├── disable-all.reg            紧急禁用全部加载项（崩溃时使用）
├── install.bat                传统 RegAsm 注册（需管理员，备选）
├── uninstall.bat              传统卸载（需管理员）
├── OfficeImageLens.dll        编译产物（本机构建生成）
├── README.md                  本文档
├── .gitignore
├── src/
│   ├── Interop.cs             IDTExtensibility2 声明与图片类型常量
│   ├── AddInBase.cs           200ms 轮询调度、浮层与看板管理
│   ├── MagnifierOverlay.cs    右上角放大镜浮层（分层窗口 + 拟 Office 风格绘制）
│   ├── ImageViewerForm.cs     图片看板（旋转/缩放/平移）
│   ├── SelectionInfo.cs       选中项描述（含浮动图片标记）
│   ├── CellImageExtractor.cs  Excel 原图提取（OpenXML: 单元格图片 + 浮动 Shape）
│   ├── ClipboardImage.cs      剪贴板取图兜底（仅 Word/PPT 与失败回退）
│   ├── Logger.cs              诊断日志（节流）
│   ├── WordAddIn.cs           Word 适配（GetPoint + CopyAsPicture）
│   ├── ExcelAddIn.cs          Excel 适配（PointsToScreenPixelsX/Y + 原图提取）
│   ├── PowerPointAddIn.cs     PowerPoint 适配
│   └── AssemblyInfo.cs        程序集 COM 可见性设置
└── tools/
    ├── preview.bat            渲染放大镜图标预览图（可选，用于调造型）
    └── LensPreview.cs         预览程序源码
```

---

## 一、构建

### 1.1 前置条件

- Windows 7 及以上
- **.NET Framework 4.x**（4.8 推荐）——`build.bat` 会依次找 64 位、32 位的 `csc.exe`
- **桌面版 Microsoft Office 2010 及以上**（必须已安装，用于提供 `Extensibility.dll`；各组件与功能的版本差异见开头「兼容性（Office 版本）」）
- 不需要 Visual Studio，不需要管理员权限

> `build.bat` 会自动定位两个依赖：
> - 编译器：`%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe`
> - Office 官方接口程序集：`Extensibility.dll`（在 GAC 中，随 Office 安装）
>
> 找不到时脚本会明确报错，按提示补装 .NET Framework 4.8 或 Office 主互操作程序集即可。

### 1.2 执行编译

在资源管理器里**双击 `build.bat`**。成功时输出：

```
Build OK: <项目目录>\OfficeImageLens.dll
```

失败时输出 `Build failed.` 或 `error CSxxxx`，按错误信息处理（最常见的是 DLL 被 Excel 占用，见 1.4）。

### 1.3 验证构建结果

```powershell
$dir = "C:\<你的路径>\OfficeImageLens"
$a = [System.Reflection.Assembly]::ReflectionOnlyLoadFrom("$dir\OfficeImageLens.dll")
$a.GetName().Name        # 必须是 OfficeImageLens
Get-Item "$dir\OfficeImageLens.dll" | Select-Object Length,LastWriteTime
```

- **程序集名必须是 `OfficeImageLens`**。注册表的 `Assembly` 字段写死了这个名字，不一致会直接加载失败（`OfficeImageLens.new` 这类临时名会导致加载项不出现）。
- 正常体积约 **70 KB**。
- 不要用临时文件名编译后直接替换正式 DLL。要验证编译，用 `tools/preview.bat`（见 1.5）。

### 1.4 常见坑：DLL 被 Excel 占用

重新编译前必须**完全退出 Word / Excel / PowerPoint**，否则报：

```
error CS0016: 未能写入输出文件 ...OfficeImageLens.dll--"另一个程序正在使用此文件"
```

即使是后台残留的 Excel 进程也会锁住 DLL。检查并处理：

```powershell
Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object Id,StartTime,MainWindowTitle
```

- `MainWindowTitle` 为空的是**残留的后台实例**（常见于用脚本实例化 COM 之后），可直接结束：
  ```powershell
  Stop-Process -Id <进程ID> -Force
  ```
- 有窗口标题的是用户打开的 Excel，请先保存文档再正常退出。

### 1.5 图标预览（可选）

放大镜图标是 GDI+ 代码绘制的（不是图片资源）。调整造型后可双击 `tools/preview.bat`，它会在 `%TEMP%` 生成几张对比图：

| 文件 | 内容 |
|---|---|
| `lens_vs_officebtn.png` | 新放大镜 vs 真实 Excel 布局按钮（检验风格是否一致） |
| `lens_new_6x.png` | 新图标 6 倍放大细节 |
| `lens_new_hover_6x.png` | 悬停态 6 倍放大 |
| `lens_compare_old_new.png` | 旧蓝色圆图标 vs 新图标 |

图标参数集中在 `src/MagnifierOverlay.cs` 的 `DrawIcon()`。

---

## 二、安装

推荐**方式 A**，不需要管理员权限。两种方式都只写当前用户（`HKCU`），不影响其他账户。

### 2.1 方式 A：用户级注册（推荐）

1. 确认 `OfficeImageLens.dll` 的路径与 `install-user.reg` 里三处 `CodeBase` 一致。
2. 双击 `install-user.reg`，在注册表编辑器提示时确认导入。
3. 重启 Office（见 2.3）。

> **关键：`CodeBase` 写的是绝对路径。**
> 默认内容类似：
> ```
> "CodeBase"="file:///C:/Users/<用户名>/WorkBuddy/.../OfficeImageLens/OfficeImageLens.dll"
> ```
> 如果把项目移动或复制到别处，必须用记事本打开 `install-user.reg`，把**三处** `CodeBase` 全部改成新路径（Word / Excel / PowerPoint 各一处），再重新导入。否则 Office 找不到 DLL，加载项不会生效。

### 2.2 方式 B：RegAsm 注册（备选）

右键 `install.bat` → **以管理员身份运行**。RegAsm 需要写 `HKCR`，普通权限会失败；脚本在失败时会明确报错。如果公司终端管控禁用了 `reg.exe`，此路不通，请用方式 A。

### 2.3 验证注册是否成功

```powershell
foreach ($app in @('Word','Excel','PowerPoint')) {
  $k = "HKCU:\Software\Microsoft\Office\$app\Addins"
  Get-ChildItem $k | ForEach-Object {
    $p = Get-ItemProperty $_.PSPath
    "$app : $($_.PSChildName)  LoadBehavior=$($p.LoadBehavior)  FriendlyName=$($p.FriendlyName)"
  }
}
```

三项都应显示 `LoadBehavior=3`、`FriendlyName=Picture Lens`。再验证 COM 组件能否实例化：

```powershell
$t = [Type]::GetTypeFromProgID('ImageLens.ExcelAddin')
$t.FullName    # 应输出 ImageLens.ExcelAddin
```

### 2.4 重启 Office 并确认加载

1. **彻底退出**所有 Office 程序（包括 1.4 提到的后台残留进程）。
2. 重新打开 Word / Excel / PowerPoint。
3. 确认加载项被勾选：
   `文件 > 选项 > 加载项 > 管理：COM 加载项 > 转到`，列表里应有 **Picture Lens** 且已勾选。
   - 本项目**没有功能区按钮**，所以功能区上看不到任何新增图标是正常的。
   - 如果出现在 `文件 > 选项 > 加载项 > 禁用项目`，说明被禁用了，选中后点「启用」。
4. 打开任意文档，选中一张图片，点击右上角出现的放大镜。

### 2.5 卸载与紧急禁用

- **卸载**：双击 `uninstall-user.reg`（或管理员运行 `uninstall.bat`），然后重启 Office。
- **紧急禁用**：如果 Excel 启动就崩溃，先双击 `disable-all.reg` 把加载项设为不加载，确认 Office 能正常打开，再排查问题。日志在 `%LOCALAPPDATA%\ImageLens\imagelens.log`。

---

## 三、使用

- **触发**：选中图片（Word 内嵌/浮动图片、Excel 单元格图片/浮动图片、PPT 图片），右上角出现放大镜；滚动文档、切换窗口、缩放视图时位置每 200ms 刷新。
- **看板尺寸**：
  - 图片小于屏幕可用区域时，按图片实际像素尺寸展开并在屏幕居中；
  - 大于屏幕时收敛到屏幕工作区，超出部分可滚动查看。
- **交互**：
  - 工具栏：缩小 / 放大 / 实际大小 / 适应窗口 / 左转 90° / 右转 90° / 关闭；
  - 鼠标滚轮缩放，按住左键拖动平移，双击还原，Esc 关闭，R 键旋转。

---

## 四、实现说明

- 没有用 VSTO，而是直接实现 `IDTExtensibility2`。一个 DLL 注册三个 ProgID，分别挂到 Word / Excel / PowerPoint。
- COM 调用全部使用 `dynamic` 后期绑定，因此不需要携带三个 Office PIA，32/64 位 Office 通用。
- **Excel 取原图不碰剪贴板**：单元格图片（「图片置于单元格中」）和浮动 Shape 都直接从 `.xlsx` 的 OpenXML 里定位到 `xl/media/imageN.*` 原始字节。这样既能拿到无白边的原图，也避免 `Copy()` 让 Excel 进入复制模式、从而收起「布局选项」浮动按钮。只有在提取失败时才回退剪贴板，并立即清除复制模式。
- **Word / PPT 仍走剪贴板**（Interop 未暴露原始图片字节），取图前保存剪贴板，取完尽量还原。
- **坐标**：Word 用 `Window.GetPoint`；Excel/PPT 用 `PointsToScreenPixelsX/Y`。注意 `Range.Left/Top` 是 point，`PointsToScreenPixels*` 接收的是 pixel，96 DPI 下按 `1pt = 4/3px` 换算。
- **Word 按钮位置**：Word 图片的 `floatingShape` 为 `false`，但它的「布局选项」按钮高度基准与 Excel 浮动图片一致。浮层按宿主名改用布局按钮实测中心高度，并留出约 14px 水平间距，既不贴住布局按钮，也不遮挡右侧的「插入批注」按钮。
- **浮层**：分层窗口（`UpdateLayeredWindow`）+ 4 倍超采样绘制再缩小，边缘平滑无绿边；作为 Excel 主窗口的 owned window 存在，不进入全局置顶组，因此不会压掉 Excel 自己的「布局选项」按钮。
- **日志**：`%LOCALAPPDATA%\ImageLens\imagelens.log`，记录检测、取图路径、坐标、浮层状态，排查时附上此文件。

---

## 五、常见问题

| 现象 | 处理 |
|---|---|
| **看不到放大镜** | 确认 Office 完全重启；检查 `COM 加载项` 里 Picture Lens 是否勾选；看日志有无 `Connect` 和 `SHOW overlay` 行。 |
| **加载项被禁用** | `文件 > 选项 > 加载项 > 禁用项目` 中重新启用。 |
| **Excel 启动时崩溃 / 提示 imagelens.exceladdin 有问题** | 先双击 `disable-all.reg` 让 Office 跳过加载项，确认能打开；再双击 `install-user.reg` 恢复并把日志发出来。当前版本已使用 Office 官方 `Extensibility.IDTExtensibility2`，UI 初始化推迟到 `OnConnection`。 |
| **布局按钮被隐藏 / 收起** | 新版本已消除剪贴板调用并改用 owned window。若仍出现，检查日志里 `OVERLAY_VISIBLE` 的 `overlap=` 是否为 `False`，以及取图是否走了 `THUMB`（走 `ORIGINAL` 才对）。 |
| **图片带白边、不是原图** | 说明回退到了 `CopyPicture` 截图。检查日志的 `cell extract` / `shape HIT` 行，确认命中了 `xl/media/imageN.*`。OneDrive 同步文件需能找到本地副本；旧版 `.xls` 等非 OpenXML 文档也走这条回退路径。 |
| **旧版 Excel 里单元格图片没有放大镜** | 「置于单元格中」是 Microsoft 365 / Excel 2024 功能，旧版不会触发该检测分支；浮动图片仍支持。详见开头「兼容性（Office 版本）」。 |
| **图片只露出一半时按钮不出现** | Word 的 `GetPoint` 在对象未完整显示时会抛错，滚动到完整可见即可。 |
| **编译报 DLL 被占用** | 见 1.4：彻底退出 Office，并结束无窗口的残留 Excel 进程。 |
| **换位置后加载项失效** | 见 2.1：同步修改 `install-user.reg` 中三处 `CodeBase` 并重新导入。 |
| **剪贴板内容被改** | Word/PPT 取图会尝试还原，但某些延迟渲染格式可能无法完整恢复；Excel 已不走剪贴板。 |
