# Zroddoc

<p align="center">
  <img src="./apps/desktop/build/icon.png" width="112" height="112" alt="Zroddoc Icon" />
</p>

<p align="center">
  <strong>专为 macOS 打造的 60/120 FPS 外科手术式无损 Word（<code>.docx</code> / <code>.docm</code>）开源编辑器</strong><br/>
  <em>Zroddoc — Surgical, byte-preserving OOXML Word editor for macOS with zero formatting corruption when sent back to Windows Microsoft Word.</em>
</p>

<p align="center">
  <a href="./LICENSE"><img src="https://img.shields.io/badge/License-MIT-blue.svg" alt="License: MIT" /></a>
  <img src="https://img.shields.io/badge/Version-1.0.0-16a34a.svg" alt="Version 1.0.0" />
  <img src="https://img.shields.io/badge/Platform-macOS%20Apple%20Silicon-0f172a.svg" alt="macOS Apple Silicon" />
  <img src="https://img.shields.io/badge/Tests-105%20Passing-2563eb.svg" alt="105 Tests Passing" />
</p>

---

![Zroddoc Editor Overview](./docs/images/editor-overview.png)

## 为什么做 Zroddoc？ / Why Zroddoc?

在 macOS 上修改 Windows 发来的复杂 `.docx` / `.docm` 文档一直很痛苦：
- **转换式编辑器（Pages / LibreOffice）**：打开时会把原文件翻译成自己的内部模型，保存导出后经常破坏原样式表、表格列宽、数学公式、页眉页脚和 VBA 宏；
- **重型套壳办公软件**：动辄数 GB、订阅弹窗多、在 Mac 触控板上容易掉帧卡顿。

**Zroddoc** 采用 **Surgical OOXML Patching（外科手术式局部 XML 修补）**：
- **未改动组件 SHA-256 逐字节原封不动**：`styles.xml`、主题、内嵌媒体、图表、SmartArt、OMML 数学公式、域代码以及 `.docm` 里的 `vbaProject.bin` 宏二进制一字节不动，每次保存自动执行 ZIP + SHA-256 完整性校验；
- **字符区间级精准补丁**：修改过的 `word/document.xml` 也不做整棵 DOM 重写，仅替换变更的字符区间，原段落属性、运行样式与微软扩展命名空间原样保留；
- **轻量、离线、60/120 FPS**：纯本地离线运行，内置实时无损体检、Windows 字体缺失预警和 XML 级 Diff 面板。

---

## v1.0.0 核心特性 / Features

### 1. 所见即所得无损编辑与跨段选中
- **真所见即所得富文本输入**：支持中文输入法（IME）、保留多 Run 样式的回车分段、防跨表/防跨分节符的安全退格合并、行内保护公式与图片不被误删。
- **跨段连续拖选编辑**：支持鼠标跨多段拖选、`Shift+Click` 与 `⌘A` 全选，一键批量改字体/字号/颜色/对齐、带格式复制/剪切与单步撤销跨段删除。
- **格式刷与保留格式粘贴**：单击刷一次 / 双击连续锁定刷（`⌘⇧C` / `⌘⇧V`）；从网页或 Word 粘贴富文本时自动保留加粗、颜色、标题与多段结构。
- **全套 Word 中英文字体 + 本机字体**：中英混排自动分写 `w:eastAsia` 与 `w:ascii`，缺失的 Windows 字体预览回退、保存原样保留。

### 2. 精确排版引擎（多栏 · 分节 · 标尺 · 表格 · 图片）
- **交互式厘米标尺与页面设置**：支持直接拖动页边距、首行缩进、左右缩进，支持 A4/Letter/B5/A5/A3/Legal、横竖版与页边距预设。
- **多栏排版与分节独立版式**：原生读写 `<w:cols>`（1/2/3 栏与栏间分隔线），支持插入下一页/连续分节符，并可针对**单个分节独立设置横竖版、分栏与页边距**。
- **表格与图片可视化操控**：鼠标直接拖动表格列宽、一键学术三线表/全框线/无框线、右合并/下合并/拆分单元格、自适应页宽；图片支持四角等比拖放缩放与 4 种原生文字环绕（嵌入/左浮/右浮/上下型）。
- **像素级分页与纯净 A4 PDF 导出**：基于实际渲染高度分页，跨页自动拆分长段落与保持纵向合并表格组完整，一键导出干净 PDF（`⌘P`）。

### 3. 专业学术论文与深度审阅
- **Word 原生页码系统**：支持底部居中/右侧、`第 X 页 / 共 Y 页`、阿拉伯数字/大小写罗马数字、分节起始页码与 **首页不同（`<w:titlePg/>` 封面不编页码）**。
- **引用工具栏**：一键生成/原地更新 **自动目录（TOC，支持点击跳转）**、**1 / 1.1 / 1.1.1 多级标题自动编号**、带 `SEQ` 域的 **图/表题注** 以及可点击的 **交叉引用（`REF` 域）**。
- **深度协同审阅**：开启红线修订模式（`<w:ins>` / `<w:del>`）后，右侧「审阅」面板支持**逐条定位、接受或拒绝修订**；「批注」面板支持微软 Word 标准 **楼中楼回复与标记已解决**（`word/commentsExtended.xml`）。

### 4. 日常贴心体验与防丢保护
- **自定义保存路径与命名弹窗**：点右上角「保存」直接自选文件夹与文件名（自动记住上次目录并保护 `.docx`/`.docm` 后缀）；已有文件按 `⌘S` 秒速原位保存。
- **底部「只看内容」抄写放大模式**：一键隐藏全部工具栏与侧边栏，防误触编辑，支持 **50%–250%** 自由缩放与 **适宽放大**，方便对照抄写与专注阅读（`⌘⇧F` / `Esc` 退出）。
- **崩溃自动恢复 & 跨保存撤销**：自动后台防崩溃快照，意外退出重启可一键恢复副本；保存后保留最近 100 步撤销/重做历史。

![Content-Only Reading Mode](./docs/images/reading-mode.png)

---

## 架构设计 / Architecture

```text
Zroddoc/
├── packages/core/     # @intact-office/core — 零重依赖纯 TypeScript 外科手术式 OOXML 无损内核
│   ├── src/xml/       # 字符区间级 Surgical XML 解析器、校验器、补丁器
│   ├── src/zip/       # 字节透传 ZIP 读写与 SHA-256 逐条目完整性审计
│   └── src/docx/      # 样式/多级编号/表格/多栏/分节/页码/目录/OMML/修订与楼中楼批注无损引擎
└── apps/desktop/      # Electron + React + TypeScript macOS 原生体验桌面应用
```

---

## 快速开始 / Quick Start

```bash
# 安装依赖 / Install dependencies
npm install

# 运行全部 105 项自动化无损与桌面测试 / Run all 105 automated tests
npm test

# TypeScript 严格类型检查 / Strict typecheck
npm run typecheck

# 构建内核与桌面端 / Build core & desktop
npm run build

# 启动桌面应用 / Launch desktop app
npm --workspace=@intact-office/desktop run start

# 打包 macOS .app 与 .dmg 安装镜像 / Package macOS .app & .dmg
CSC_IDENTITY_AUTO_DISCOVERY=false npm run package:dmg
```

---

## 已知边界 / Known Scope

- 专注于现代 `.docx` / `.docm` 格式（不含旧版二进制 `.doc` 或密码加密文件）；
- VBA 宏（`.docm`）、图表、SmartArt 与 OMML 数学公式采用**锁定原样无损保留**策略（数学公式支持高质量渲染预览，但不运行宏、不原地重绘图表）；
- Mac 缺少原字体时，预览优先使用内置替代字体，换行和分页可能不同。仅预览不会改写文档中的字体名称。

---

## 外观设置

启动页封面等比铺满整个窗口，窗口比例与图片不同时边缘会裁切。按 ⌃⌘F 可切换全屏。点击左下角的「设置」或按 ⌘, 切换主题。默认跟随系统，也可固定为素白或墨黑。动效可暂停，并遵循 macOS 的减弱动态效果设置。主题仅影响界面，文档内容与打印样式保持独立。

普通构建只包含黑白主题。制作个人版时，可在运行 `npm run package:mac` 前将环境变量 `ZRODDOC_COVERS_DIR` 指向自己的素材目录。目录中需有 7 张 JPG，文件名分别以 `01-`、`02-`、`04-`、`05-`、`06-`、`07-` 和 `08-` 开头。旧版的 `03-` 会被忽略。构建时将图片打入应用，建议使用 16∶9 横图。公开发布前请核对图片的分发授权。

## 文档字体

在右侧「体检 → 文档字体」查看当前文字使用的字体。用「导入字体」选择有授权的 TTF、TTC、OTF 或 OTC 文件，在 macOS 字体册确认安装。返回应用后自动刷新，也可以点「重新检测」。

以下字体随应用离线提供，仅在应用内加载。字体文件各自遵循 SIL Open Font License 1.1，许可证和版权声明随文件放在同一目录。

- Calibri 使用 [Carlito](https://github.com/google/fonts/tree/main/ofl/carlito) 替代预览。[许可证](apps/desktop/public/fonts/Carlito-LICENSE.txt)
- 宋体使用 [思源宋体 CN](https://github.com/adobe-fonts/source-han-serif/tree/release/Variable/TTF/Subset) 替代预览。[许可证](apps/desktop/public/fonts/SourceHanSerif-LICENSE.txt)
- 微软雅黑、黑体使用 [思源黑体 CN](https://github.com/adobe-fonts/source-han-sans/tree/release/Variable/TTF/Subset) 替代预览。[许可证](apps/desktop/public/fonts/SourceHanSans-LICENSE.txt)

## License

[MIT](./LICENSE) © Zroddoc Contributors
