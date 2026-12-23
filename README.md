# Office 图片放大镜插件（Picture Lens）

一个同时挂在 **Word / Excel / PowerPoint 桌面版**上的 COM 加载项。选中图片后，图片右上角浮出一个与 Office「布局选项」按钮同风格的放大镜；点开后弹出图片看板，支持旋转、缩放、平移。

---

## 兼容性（Office 版本）

> 结论先说：**Word / Excel / PowerPoint 桌面版 2010 及以上**（含 2013、2016、2019、2021、2024 与 Microsoft 365），32 位 / 64 位均可；个别 Excel 新特性只在新版上生效，见下表。

| 组件 | 支持版本 | 说明 |
|---|---|---|
| Word | 2010 及以上、Microsoft 365 桌面版 | 嵌入型（InlineShape）与浮动型（Shape）图片；已保存的 `.docx` 优先走 OpenXML 原图提取，失败回退剪贴板 |
| Excel | 2010 及以上、Microsoft 365 桌面版 | 浮动图片（Shape）；`.xlsx` / `.xlsm` 优先走 OpenXML 原图提取，失败回退剪贴板 |
| PowerPoint | 2010 及以上、Microsoft 365 桌面版 | 选中的 Shape 图片；已保存的 `.pptx` 优先走 OpenXML 原图提取，失败回退剪贴板 |
| Excel「置于单元格中」图片 | **Microsoft 365 / Excel 2024** | 微软官方标注的适用范围。Excel 2019 及更早版本没有该功能，检测分支不会触发；Excel 2021 未列入官方适用范围，不作保证 |

**为什么能跨版本**：插件实现的是 Office 官方 `Extensibility.IDTExtensibility2`，COM 调用全部用 `dynamic` 后期绑定，不携带任何版本的 PIA；程序集以 AnyCPU 编译，注册项使用版本无关的 `HKCU\Software\Microsoft\Office\<App>\Addins`。因此各版本、32/64 位共用同一份 DLL 和同一套安装脚本。

**其他边界**：

- 需要 Windows 7 及以上、.NET Framework 4.x；编译依赖随 Office 安装的 `Extensibility.dll`（见 1.1）。
- 仅支持 **Windows 桌面版 Office**。Web 版、Mac 版、WPS，以及 Office 2007 及更早版本不在支持范围内。
- 原图提取依赖 `.docx` / `.xlsx` / `.xlsm` / `.pptx` 的 OpenXML 包结构；老式二进制文档（`.doc` / `.xls` / `.ppt`）会回退到剪贴板缩略图，可能带白边或受显示尺寸限制。未保存的新插入图片、链接图片、Word 页眉/页脚/文本框内的图片、PPT 形状填充/组合内/SmartArt 图片也会回退。
- 放大镜图标是仿 Office「布局选项」按钮绘制的；在带该按钮的版本上视觉一致，在更老的版本上照常显示，只是没有"同款"按钮可对比。

> 本表依据代码依赖（后期绑定 COM、OpenXML / richValue 结构）与微软官方功能适用版本整理，并非逐版本实机回归的结论。新版 Office 若改动图片数据结构，原图提取会先回退到剪贴板。

---

## 下载与版本

- 仓库地址：<https://github.com/hyjprprr/OfficeImageLens>
- 最新发布：[v0.0.3](https://github.com/hyjprprr/OfficeImageLens/releases/tag/v0.0.3) —— 修复双屏不同缩放比 / 桌面分辨率变化后 Word 放大镜位置大幅偏离、消失或偏高的问题，包含编译好的 `OfficeImageLens.dll`、安装/卸载脚本、源码与本文档。
  - 发布包名：`OfficeImageLens-v0.0.3.zip`，直接下载解压后按「二、安装」操作即可，无需自己编译。
- 克隆源码：`git clone https://github.com/hyjprprr/OfficeImageLens.git`
  - 注意：仓库按 `.gitignore` 规则**不跟踪 `*.dll`**，克隆后需先运行 `build.bat` 生成 DLL，或直接下载上面的 release 包。

| 版本 | 内容 |
|---|---|
| v0.0.3 | 修复双屏混合 DPI / 分辨率变化后 Word 放大镜错位、消失与偏高：`Window.GetPoint` 返回对象所在显示器的物理像素，改为按对象自身尺寸反推比例并以显示器起点为基准换算回宿主坐标系（X/Y 分别处理纵向偏移），跨屏拖动与显示设置变化自动收起浮层并清缓存；浮层改用宿主 Win32 窗口矩形做边界、关闭 DPI 自动缩放并做落点自校准，避免被 `Screen.WorkingArea` 钳到屏幕边缘。 |
| v0.0.2 | 修复 Excel 页面缩放后放大镜锚点偏移：`Range/Shape.Left/Top` 到屏幕像素的换算补上 `ActiveWindow.Zoom` 与 DPI；Word / PPT 定位日志补记 Zoom。 |
| v0.0.1 | 首版：Word / Excel / PowerPoint 图片放大镜与看板；Excel OpenXML 原图提取（含单元格图片，限 Microsoft 365 / Excel 2024）；Word `.docx` 与 PowerPoint `.pptx` OpenXML 原图提取（内嵌图按序号、浮动图按形状 ID / 尾号匹配），失败回退剪贴板；Word 放大镜按钮与「布局选项」对齐。 |

---

## 目录结构

```
OfficeImageLens/
├── build.bat                  编译脚本（输出 OfficeImageLens.dll）
├── install-user.bat           用户级 COM 注册（推荐，免管理员；路径自动计算）
├── install-user.reg           用户级注册模板（占位符，需手动替换后导入）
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
│   ├── DocumentImageExtractor.cs  Word 原图提取（docx OpenXML: 内嵌图 + 浮动 Shape）
│   ├── PresentationImageExtractor.cs  PPT 原图提取（pptx OpenXML: slide 序号 + 形状名）
│   ├── ClipboardImage.cs      剪贴板取图兜底（仅失败回退）
│   ├── Logger.cs              诊断日志（节流）
│   ├── WordAddIn.cs           Word 适配（GetPoint + docx 原图优先 / CopyAsPicture 回退）
│   ├── ExcelAddIn.cs          Excel 适配（PointsToScreenPixelsX/Y + 原图提取）
│   ├── PowerPointAddIn.cs     PowerPoint 适配（pptx 原图优先 / Shape.Copy 回退）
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

放大镜图标是 GDI+ 代码绘制的（不是图片资源）。调整造型后可双击 `tools/preview.bat`，它会在 `%TEMP%` 生成几张对比图。需要「与真实 Office 按钮对比」那张时，把截图作为第二个参数传给 `preview.bat`（例如拖到批处理文件上），源码里不保存任何截图路径：

| 文件 | 内容 |
|---|---|
| `lens_vs_officebtn.png` | 新放大镜 vs 真实 Excel 布局按钮（可选，需传入截图路径） |
| `lens_new_6x.png` | 新图标 6 倍放大细节 |
| `lens_new_hover_6x.png` | 悬停态 6 倍放大 |
| `lens_compare_old_new.png` | 旧蓝色圆图标 vs 新图标 |

图标参数集中在 `src/MagnifierOverlay.cs` 的 `DrawIcon()`。

---

## 二、安装

推荐**方式 A**，不需要管理员权限。两种方式都只写当前用户（`HKCU`），不影响其他账户。

### 2.1 方式 A：用户级注册（推荐）

1. 确保 `OfficeImageLens.dll` 与脚本位于同一目录（先运行 `build.bat`，或从 Release 解压整套文件）。
2. 双击 `install-user.bat`。它按**脚本自身所在目录**自动算出 `CodeBase` 并写入注册表，无需编辑任何文件。
3. 重启 Office（见 2.3）。

> **路径从哪来**：`install-user.bat` 用 `%~dp0` 取自身目录，拼出 `file:///...` 形式的 DLL 地址。项目移动或复制到别处后，重新运行一次脚本即可，不用手改路径。
>
> `install-user.reg` 只是**模板**：三处 `CodeBase` 均为占位符 `__DLL_FILE_URL__`，不含任何本机目录信息，也不建议直接双击导入。只有确实想手动导入时，才需要把占位符替换成自己 DLL 的 `file:///` 地址。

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
- **Word 已支持 docx 原图**：`word/document.xml` 里按 `wp:docPr`（浮动图）或 `wp:inline` 序号（内嵌图）定位 `a:blip/@r:embed`，经 `word/_rels/document.xml.rels` 读到 `word/media/imageN.*` 原始字节；文档被独占或未保存时先 `SaveCopyAs` 临时副本再读。日志记 `W doc extract HIT` 与 `W capture: ORIGINAL`。链接图片、页眉/页脚图片、老式 `.doc` 无法走这条路，仍回退剪贴板。
- **PPT 已支持 pptx 原图**：用 COM `SlideIndex` 在 `ppt/presentation.xml` 的 `sldIdLst` 里映射真实 slide part（不靠 `slideN.xml` 文件名猜），再按 `p:cNvPr/@name` 找 `a:blip/@r:embed`，经 slide rels 读 `ppt/media/imageN.*` 原始字节；被独占或未保存时先 `SaveCopyAs` 临时副本。日志记 `P ppt extract HIT` 与 `P capture: ORIGINAL`。一页多图且名字对不上时不猜图、直接回退，只有唯一一张 `p:pic` 时才兜底。链接图片、形状填充/组合内图片、老式 `.ppt` 仍回退剪贴板。
- **坐标**：Word 用 `Window.GetPoint`，PPT 用 `DocumentWindow.PointsToScreenPixelsX/Y`，两者返回值已随视图缩放变化。Excel 的 `Window.PointsToScreenPixelsX/Y(m)` 实际是「A1 屏幕原点 + m 像素」（m 是像素，不是 point），而 `Range/Shape.Left/Top` 是文档 point；因此必须先按 `DPI/72 × Zoom/100` 换算成像素，否则缩放后放大镜会按 Zoom 比例整体偏移。三个宿主都把当前 Zoom 写进定位日志。
- **分辨率 / DPI 变化与跨屏拖动**：Word 的 `Window.GetPoint` 返回的是「对象所在显示器的物理 DPI」像素，而浮层（WinForms）用的是宿主进程的系统 DPI 坐标系。Office 为系统 DPI 感知，双屏缩放比不同时（如 2K 屏 125% = 120 DPI、大屏 175% = 168 DPI），把窗口拖到大屏后同一张图的 `GetPoint` 宽度会从 692 变成 969（正好 168/120 = 1.4 倍），锚点整个偏掉。现在 `WordAddIn.GetBounds` 用「对象 point 尺寸 × Zoom × 系统 DPI」反推 `ratio = GetPoint 宽度 / 应有宽度`，再按**显示器起点相对换算** `x_host = 屏起点_host + (x_phys - 屏起点_phys) / ratio` 把 left/top/width/height 映射回宿主坐标系（`W_BOUNDS_SCALE`）；注意不能直接把绝对坐标除以 ratio，否则大屏 x=2560 起的坐标会整体左移 732px，按钮跑到图片左上角；纵向副屏起点不按 ratio 缩放（GetPoint 物理 Y 起点 253 而浮层窗口落点基准仍是宿主坐标 181，多算一次会偏高约 72 物理像素）。`ratio` 从对象自身尺寸反推，不受 `GetDpiForMonitor` 在系统 DPI 感知进程里被虚拟化成 120 的影响；宽高两方向系数矛盾才拒绝（`W_BOUNDS_STALE`）。`AddInBase` 通过 `SystemEvents.DisplaySettingsChanged` + 每 tick 比对虚拟桌面尺寸/宿主所在显示器感知切换，瞬间收起浮层并清空位置缓存；浮层改用宿主窗口 Win32 矩形做边界并拒绝被钳制超过 64px（`OVERLAY_BOGUS`），同时关闭 WinForms 的 DPI 自动缩放。
- **Word 按钮位置**：Word 图片的 `floatingShape` 为 `false`，但它的「布局选项」按钮高度基准与 Excel 浮动图片一致。浮层按宿主名改用布局按钮实测中心高度，并留出约 14px 水平间距，既不贴住布局按钮，也不遮挡右侧的「插入批注」按钮。
- **浮层**：分层窗口（`UpdateLayeredWindow`）+ 4 倍超采样绘制再缩小，边缘平滑无绿边；作为 Excel 主窗口的 owned window 存在，不进入全局置顶组，因此不会压掉 Excel 自己的「布局选项」按钮。
- **日志**：`%LOCALAPPDATA%\ImageLens\imagelens.log`，记录检测、取图路径、坐标、浮层状态，排查时附上此文件。

---

## 五、常见问题

| 现象 | 处理 |
|---|---|
| **看不到放大镜** | 确认 Office 完全重启；检查 `COM 加载项` 里 Picture Lens 是否勾选；看日志有无 `Connect` 和 `SHOW overlay` 行。 |
| **加载项被禁用** | `文件 > 选项 > 加载项 > 禁用项目` 中重新启用。 |
| **Excel 启动时崩溃 / 提示 imagelens.exceladdin 有问题** | 先双击 `disable-all.reg` 让 Office 跳过加载项，确认能打开；再运行 `install-user.bat` 恢复并把日志发出来。当前版本已使用 Office 官方 `Extensibility.IDTExtensibility2`，UI 初始化推迟到 `OnConnection`。 |
| **布局按钮被隐藏 / 收起** | 新版本已消除剪贴板调用并改用 owned window。若仍出现，检查日志里 `OVERLAY_VISIBLE` 的 `overlap=` 是否为 `False`，以及取图是否走了 `THUMB`（走 `ORIGINAL` 才对）。 |
| **图片带白边、不是原图** | 说明回退到了 `CopyPicture` 截图。Word 检查日志的 `W doc extract HIT` 与 `W capture: ORIGINAL`，PPT 检查 `P ppt extract HIT` 与 `P capture: ORIGINAL`，Excel 检查 `cell extract` / `shape HIT` 是否命中 `xl/media/imageN.*`。OneDrive 同步文件需能找到本地副本；未保存的新图、链接图片、旧版 `.doc` / `.xls` / `.ppt` 也会走回退。 |
| **旧版 Excel 里单元格图片没有放大镜** | 「置于单元格中」是 Microsoft 365 / Excel 2024 功能，旧版不会触发该检测分支；浮动图片仍支持。详见开头「兼容性（Office 版本）」。 |
| **图片只露出一半时按钮不出现** | Word 的 `GetPoint` 在对象未完整显示时会抛错，滚动到完整可见即可。 |
| **编译报 DLL 被占用** | 见 1.4：彻底退出 Office，并结束无窗口的残留 Excel 进程。 |
| **换位置后加载项失效** | 见 2.1：重新运行 `install-user.bat`，它会按新位置自动重算 `CodeBase`。 |
| **剪贴板内容被改** | PPT / Word 走回退路径时会尝试还原，但某些延迟渲染格式可能无法完整恢复；Word、PPT 的原图提取与 Excel 均不碰剪贴板。 |
