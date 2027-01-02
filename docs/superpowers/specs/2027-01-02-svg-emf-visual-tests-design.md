# SVG 与 EMF 视觉一致性对比测试设计

日期：2027-01-02
状态：已评审设计（待生成实施计划）

## 1. 背景与目标

预览管线将 draw.io 导出的官方 SVG 经 SVG.NET 转为矢量 EMF/WMF。历史上已经出现过多类"转换后视觉失真"问题：

- 中文字体名未映射导致回退到 `Microsoft Sans Serif`，中文粗体丢失；
- `Helvetica` 等 Windows 未安装字体回落、CJK 文本被 GDI 回退到宋体；
- draw.io 33 的 `light-dark()` / `var(--ge-adaptive-fg)` 自适应颜色被误渲染；
- draw.io 富文本标签的 `<b>`/`<strong>` 只存在于 `<foreignObject>`，其 `<text>` 回退为纯文本，导致富文本加粗在预览中消失。

现有 `PreviewTests` 主要验证局部像素特征与成败断言，无法系统性地发现"整体看起来不一样"的视觉回归。本设计建立一套专门的视觉回归测试，将 **draw.io 官方导出的 PNG 参考图** 与 **同一 SVG 经 `SvgNetPreviewConverter` 转 EMF 后回放出的位图** 进行定量对比，作为自动门禁并输出可定位差异的报告。

### 成功标准

1. 新增 `DrawioOleServer.Tests.exe visual` 套件，覆盖 20 个细粒度 `.drawio` 夹具（19 个新特性夹具 + 现有 `fixtures/sample.drawio`），全部通过。
2. 自动判定使用可配置的双指标（像素差异率 + SSIM），每个夹具可单独配置阈值。
3. 失败或每次运行时均输出 `out/visual-report/` 下的参考图、EMF 回放图、差异热力图、并排对比图和指标文本。
4. `scripts/test-visual.ps1` 可单独运行；`scripts/acceptance.ps1` 将其纳入自动门禁。
5. 新夹具暴露的真实视觉差异在本次实现中修复到全部通过，不设 `expected-diff` 豁免。
6. 闸门确实能捕获已知类型的回归：通过负向验证确认关闭字体映射、富文本加粗提升、自适应颜色归一化时相关夹具失败。

### 非目标

- 不替换现有 `PreviewTests`、`RealFileTests` 或 Office GUI 验收脚本。
- 不建立仓库内 golden PNG 基线；参考图每次由当前 draw.io/WebView2 实时导出。
- 不引入第三方图像处理或测试库依赖，仅使用现有 .NET Framework / `System.Drawing` / WebView2。
- 不测试 WMF 回放视觉（本套件只比对 SVG 参考与 EMF；WMF 由 EMF 经同一组记录重放生成）。
- 不覆盖不同 DPI/缩放比例的跨机器像素级一致性（测试在统一 96 DPI 进程感知设置下运行，并统一按参考 PNG 尺寸回放 EMF）。

## 2. 关键决策

| 决策 | 选择 | 理由 |
| --- | --- | --- |
| 主要用途 | 自动门禁 + 差异报告 | 既能阻止视觉回归，又能通过产物定位问题 |
| SVG 参考渲染 | 隐藏 WebView2 + draw.io 官方导出 PNG | 与用户实际在 draw.io 中看到的效果一致；复用已有组件 |
| 实现路线 | C# `VisualTests` 套件（方案 A） | 与现有测试/构建模式一致，不引入外部工具依赖 |
| 运行入口 | 独立 `visual` 套件 + `scripts\test-visual.ps1` + `acceptance.ps1` 门禁，不加入 `all` | 保持快速单测耗时；视觉门禁在验收流程中强制运行 |
| 判定策略 | 像素差异率 + SSIM 双指标 + 每夹具可配置容差 | 容忍 Chromium 与 GDI+ 的抗锯齿/字体 hinting 差异，同时能捕获真实视觉回归 |
| 夹具规模 | 细粒度全特性集 15~20 个 | 每个夹具聚焦一类特性，失败时定位清晰 |
| 当前差异处理 | 本次修复到全部通过 | 新门禁必须全绿；不通过豁免掩盖真实问题 |
| 图像比较依赖 | `System.Drawing` 自实现，无新依赖 | 仓库强调离线/最小依赖；避免引入运维负担 |

## 3. 架构与组件

### 3.1 修改/新增文件

1. **`src/DrawioOleServer/PreviewRenderer.cs`**
   - 新增内部方法 `RenderSvgAndPng(string xml, int timeoutMs, out string svg, out byte[] png)`：
     - 复用已有静态隐藏 WebView2 会话（`Ensure`、`s_bridge`）；
     - 每个夹具调用一次 `RequestInitialLoad(xml)` + `WaitForLoad(timeoutMs)`；
     - 同一次渲染中依次 `ExportSvg(timeoutMs)` 与 `ExportPng(timeoutMs)`，返回两者；
     - 失败返回 null/空并写入 `Program.LogWrite`，不抛到外层导致进程崩溃。
   - 现有 `RenderSvg` 与编辑窗口行为保持不变。

2. **`tests/VisualTests.cs`**（新文件）
   - `public static int Run()`：遍历用例清单，执行比较、写出产物、汇总 PASS/FAIL 数量并按失败数返回退出码。
   - 内部包含：
     - 用例定义结构与 20 个用例配置；
     - EMF 回放与参考 PNG 归一化；
     - 双指标计算（像素差异率、SSIM）与判定；
     - 差异图/并排图/指标/汇总报告生成。

3. **`tests/RunTests.cs`**
   - 映射表新增 `{ "visual", "VisualTests" }`。
   - `all` 的套件数组**不包含** `VisualTests`。
   - 现有 `Shutdown()` 清理逻辑保持，确保测试进程退出前释放隐藏 WebView2。

4. **`scripts/test-visual.ps1`**
   - 纯 ASCII、兼容 PowerShell 5.1；
   - 引用 `scripts\_test-run.ps1`，调用 `Invoke-TestSuite -exeArgs @('visual') -timeoutSec 300`；
   - 输出报告目录路径；
   - 失败/超时后清理仅属于本次测试进程的 WebView2 子进程（按父进程 PID / 命令行中的测试用户数据目录识别），不误杀用户其他 WebView2 应用。

5. **`scripts/acceptance.ps1`**
   - 构建完成后调用 `Invoke-TestSuite -exeArgs @('visual') -timeoutSec 300` 作为门禁。
   - 失败即按现有机制中止验收；失败时保留 `out/visual-report/`。

6. **`fixtures/visual/*.drawio`**
   - 18 个细粒度夹具，外加引用现有 `fixtures/sample.drawio`。
   - `.gitignore` 增加放行规则（例如 `!fixtures/visual/` 与 `!fixtures/visual/*.drawio`，或改成 `!fixtures/**/*.drawio`）。
   - `build.ps1` 已有递归拷贝 `fixtures` 到 `out\fixtures`，无需额外逻辑。

7. **文档**
   - `docs/HANDOVER.md`、`docs/AGENT-HANDOVER.md`：新增视觉对比测试的运行方式、报告位置、阈值配置位置；
   - `docs/acceptance-notes.md`：记录新增门禁与本次验收结果。

### 3.2 数据流

```text
fixture.drawio
  ├─ 隐藏 WebView2 + draw.io ─► 官方 SVG ─► SvgNetPreviewConverter ─► 真矢量 EMF
  └─ 隐藏 WebView2 + draw.io ─► 官方 PNG（Chromium 参考渲染）
                                                        │
EMF ── PlayEnhMetaFile 按 PNG 尺寸回放 ──► 位图 ─────────┤
                                                        ▼
                                          归一化（白底、同尺寸）
                                                        ▼
                                     像素差异率 + SSIM ─► PASS/FAIL
                                                        ▼
                                        out/visual-report/<case>/
```

一个测试进程内复用同一个隐藏 WebView2 会话，顺序加载各夹具；每个夹具仍各自调用 `Convert`、回放和比较。

## 4. 视觉比较算法与指标

### 4.1 图像归一化

- 参考图（`reference.png`）：
  - 来自隐藏 draw.io 的 `ExportPng`；
  - 将透明像素按 alpha 合成到纯白背景（`out = rgb * a + 255 * (1 - a)`）；
  - 作为比较基准尺寸。
- EMF 图（`emf.png`）：
  - `SvgNetPreviewConverter.Convert(svg, png, extent)` 必须返回 `IsVector == true` 且 `Emf.Length > 0`；返回 PNG fallback 视为失败；
  - `SetEnhMetaFileBits` 后用 `PlayEnhMetaFile` 回放到 `new Bitmap(reference.Width, reference.Height)` 的白色画布，目标矩形 `(0, 0, width, height)`；
  - 使用 `GraphicsUnit.Pixel` / 无额外缩放变形。
- 两侧统一转为 `Format32bppArgb`（alpha 全为 255，已合成白底）；尺寸不一致直接失败。

### 4.2 指标定义

1. **像素差异率 `diffRatio`**
   - 逐像素计算 `d = max(|ΔR|, |ΔG|, |ΔB|)`；
   - `PixelTolerance` 默认 `32`；
   - 若 `d > PixelTolerance` 则该像素计为显著差异；
   - `diffRatio = 显著差异像素数 / (width * height)`；
   - 用例可覆盖 `PixelTolerance`。

2. **结构相似度 `SSIM`**
   - 对两侧亮度（`0.299R + 0.587G + 0.114B`）计算 SSIM；
   - 采用标准 11×11 高斯窗口（`sigma = 1.5`），边界按有效重叠区域归一化；
   - 输出 `[0, 1]` 区间的整体 SSIM（必要时对窗口均值加权）；
   - 用来捕获布局、字形、线条结构变化并容忍细小抗锯齿亮度差。

3. **辅助报告指标（不单独参与判定）**
   - `meanAbsDiff`：所有像素三通道绝对差的平均（0~255）；
   - `changedPixels`：显著差异像素数；
   - `diffBBox`：显著差异像素包围盒（无差异时为 `none`）；
   - 参考图/EMF 图尺寸；
   - SVG 字符数、PNG 字节数、EMF 字节数。

### 4.3 通过条件

- 用例通过当且仅当：
  - `diffRatio <= MaxDiffRatio` 且
  - `SSIM >= MinSsim` 且
  - 没有转换/回放/导出错误。
- 每个用例可在 `VisualTests.cs` 的用例表中集中覆盖 `PixelTolerance`、`MaxDiffRatio`、`MinSsim`；未配置使用全局默认值。
- 全部 20 个用例必须通过；套件返回失败用例数，任一失败即退出码非零。

## 5. 阈值校准与负向验证

1. **基线测量**
   - 实现完成后先运行一次视觉套件（或临时校准输出），记录每个夹具实测 `diffRatio`、`SSIM`、`meanAbsDiff`。
   - 阈值按实测基线留出抗锯齿/字体 hinting 余量设置；阈值表集中维护，不在比较代码中散落魔法数字。

2. **负向验证**（确认门禁确实有效）
   - 通过临时修改/环境变量开关或测试副本，分别验证以下退化会让相关夹具稳定失败：
     - 禁用 `RegisterLocalizedFonts()` 的字体别名/fallback；
     - 禁用 `PromoteHtmlTextFormatting()` 的富文本加粗提升；
     - 禁用 `NormalizeAdaptiveColors()`；
     - 若其他夹具对应已知布局/颜色/变换风险，也做相应负向抽查。
   - 负向验证不长期留在验收流程中，只用于本次校准判断阈值是否过松。

3. **夹具调整原则**
   - 若某夹具目标元素占画面比例太小导致退化不触发门禁，调整夹具尺寸/字号/占比，而不是放宽阈值掩盖问题。
   - 若夹具暴露真实转换缺失，先修复实现；仅对不可消除的 Chromium/GDI+ 抗锯齿噪声使用容差，并在用例说明中注明。

## 6. 夹具清单（20 个用例）

所有新夹具置于 `fixtures/visual/`，内容为 draw.io 可直接打开的 `.drawio` 文件。

| 用例名 | 文件 | 覆盖特性 |
| --- | --- | --- |
| 基础形状 | `fixtures/visual/shapes-basic.drawio` | 矩形、圆角矩形、椭圆、菱形、多边形、填充/描边颜色、描边粗细 |
| 连线与箭头 | `fixtures/visual/edges-arrows.drawio` | 直线/折线/曲线连接、起止箭头、经典/开放/块箭头、线宽 |
| 虚线曲线 | `fixtures/visual/edges-dashed-curves.drawio` | 虚线与点线、曲线连接、折点/拐点 |
| 路径曲线 | `fixtures/visual/paths-curves.drawio` | 自由曲线、弧线、圆角/弯曲路径、闭合路径 |
| 变换旋转 | `fixtures/visual/transforms-rotation.drawio` | 旋转、缩放、翻转、组合平移 |
| 叠放层级 | `fixtures/visual/shapes-overlap.drawio` | 重叠形状、z-order、带边框遮挡关系 |
| 基础颜色 | `fixtures/visual/colors-basic.drawio` | 深色/浅色填充、黑白对比、文字颜色 |
| 自适应颜色 | `fixtures/visual/colors-adaptive.drawio` | draw.io 33 的 `light-dark()`/`var(--ge-adaptive-fg)` 解析为浅色主题 |
| 透明度 | `fixtures/visual/opacity-transparency.drawio` | 填充/描边/文字透明度、半透明叠加 |
| 渐变 | `fixtures/visual/gradients.drawio` | 线性/径向渐变填充与描边 |
| 线型线帽 | `fixtures/visual/stroke-styles.drawio` | 多种虚线模式、圆角/平头/方头线帽与连接 |
| 拉丁字体 | `fixtures/visual/text-latin.drawio` | `Helvetica`/`Arial`/`Times New Roman`/`Courier New`/`Verdana` 等字体映射 |
| 中文字体 | `fixtures/visual/text-cjk-fonts.drawio` | `Microsoft YaHei`、`SimSun`、`SimHei`、`KaiTi`、`FangSong`、`DengXian` |
| 常见中文字体扩展 | `fixtures/visual/text-cjk-extended.drawio` | 微软雅黑 Light/UI/UI Light、微软正黑体及 Light/UI、新宋体、等线 Light、幼圆、隶书、华文宋体/楷体/仿宋/中宋/细黑/新魏/行楷/隶书/彩云/琥珀、方正舒体/姚体 |
| 多行对齐 | `fixtures/visual/text-multiline-align.drawio` | 自动换行、多行文本、左右居中/顶底垂直对齐 |
| 整格加粗 | `fixtures/visual/text-bold-whole.drawio` | 整格 `fontStyle=1`，拉丁/中文分别与常规字重并排对比 |
| 富文本加粗 | `fixtures/visual/text-bold-rich.drawio` | `<b>`/`<strong>`/内联 `font-weight` 整段与局部加粗 |
| 字号跨度 | `fixtures/visual/text-size-small-large.drawio` | 9~12px 小字号与 24~40px 大字号，检查 hinting/缩放差异 |
| 嵌入图片 | `fixtures/visual/images-datauri.drawio` | data URI PNG/SVG 图片与缩放 |
| 真实复杂图 | `fixtures/sample.drawio` | 现有火车控制系统全图，覆盖综合图形、中文粗体与布局 |

## 7. 报告产物

每次运行重建 `out/visual-report/`（位于 gitignored 的 `out/` 下）：

```text
out/visual-report/
  summary.txt
  <case>/
    reference.png      # draw.io 导出的官方 PNG（白底合成后或原始带 alpha）
    emf.png            # EMF 回放结果
    diff.png           # 差异热力图：显著差异红色高亮，其余灰度淡显
    compare.png        # 参考图 | EMF 图 | 差异图 水平并排
    metrics.txt        # 实际指标、阈值、尺寸、字节数、PASS/FAIL、错误信息
```

- `summary.txt` 每行给出用例名、结果、`diffRatio`、`SSIM`、阈值与产物目录；末尾给出总体 PASS/FAIL 与失败数量。
- `metrics.txt` 中保留 EMF fallback、导出失败等错误详情。
- 控制台输出保持简洁：每个用例一行结果与指标；失败时打印 `metrics.txt`/报告路径，便于在 acceptance 日志中定位。

## 8. 错误处理与进程清理

- 夹具不存在或为空：该用例失败并记录错误，继续后续用例。
- 隐藏 WebView2 导出 SVG/PNG 为空或超时：用例失败并记录错误，继续后续用例。
- `Convert` 抛异常、返回 null、`IsVector == false`、EMF 为空：用例失败。
- EMF 回放返回 false 或图像尺寸异常：用例失败。
- 比较阶段任何异常都只导致当前用例失败，不崩溃整个进程。
- 套件结束时由现有 `RunTests.Main` 调用 `PreviewRenderer.Shutdown()` 与 `EditorWindow.Shutdown()`。
- `scripts/test-visual.ps1` 依赖 `_test-run.ps1` 的超时 watchdog；额外在退出/超时路径按进程树清理本次测试启动的 WebView2 子进程（仅限该测试进程的后代），不按进程名全局杀 `msedgewebview2.exe`。

## 9. 集成与运行方式

- 单独运行：
  - `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-visual.ps1`
  - 或构建后直接 `out\DrawioOleServer.Tests.exe visual`
- 验收流程：`scripts\acceptance.ps1` 在 `build.ps1` 之后调用 `Invoke-TestSuite -exeArgs @('visual') -timeoutSec 300` 作为自动门禁。
- 快速单测：`DrawioOleServer.Tests.exe all` 行为不变，不启动 WebView2。
- 报告位置固定为 `out\visual-report\`，失败时 acceptance 日志输出该路径。

## 10. 后续维护约定

- 新增视觉特性时：
  1. 添加细粒度 `.drawio` 夹具（建议每文件一主题）；
  2. 在 `VisualTests.cs` 用例表注册名称、路径与阈值；
  3. 运行一次获取实测指标，设置带余量阈值；
  4. 用对应负向改动确认门禁能捕获回归。
- 阈值调整需说明原因，并避免仅仅为"让它通过"而无限放宽；优先修复实现或调整夹具占比。
- 不将 `out/visual-report/` 纳入版本控制。
- 文档保持 `HANDOVER.md`、`AGENT-HANDOVER.md`、`acceptance-notes.md` 中的运行方式与报告位置同步。

## 11. 风险与应对

| 风险 | 应对 |
| --- | --- |
| Chromium 与 GDI+ 字体抗锯齿/字宽差异导致误报 | 用 `PixelTolerance` 与 SSIM 双指标；阈值逐夹具按实测校准；必要时调整夹具字号/占比；不把抗锯齿噪声当作豁免掩盖真实差异 |
| SVG.NET 对渐变/透明度/滤镜/图片等支持有限导致新夹具失败 | 按"本次修复到全部通过"原则先修预处理/转换；若属于 SVG.NET 明确不支持且无法在不破坏现有行为下补齐的能力，再按用户确认调整实现或方案，不静默放宽容差 |
| 20 个夹具顺序启动 WebView2 较慢 | 单进程复用同一隐藏会话；300s 超时；不进 `all` 快速单测 |
| 隐藏 WebView2 残留进程 | `PreviewRenderer.Shutdown` + `_test-run` watchdog + 仅按测试进程后代清理 |
| 阈值过松导致门禁失效 | 基线校准 + 负向验证（字体映射、富文本加粗、自适应颜色等）确认相关夹具失败 |
| 参考 PNG 与 EMF 尺寸/DPI 不一致 | 统一按参考 PNG 尺寸回放 EMF，两侧合成到白底；尺寸不一致直接失败 |
