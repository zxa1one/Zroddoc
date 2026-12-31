<p align="center">
  <img src="./apps/desktop/build/icon.png" width="104" height="104" alt="Zroddoc 深色底红色折纸 Z 图标" />
</p>

<h1 align="center">Zroddoc</h1>

<p align="center">
  <strong>在 Mac 上离线编辑 Word 文档，保留原文件里没改动的部分。</strong><br>
  An offline Word editor for macOS that preserves untouched parts of DOCX and DOCM files.
</p>

<p align="center">
  <a href="https://github.com/zxa1one/Zroddoc/releases/download/v1.0.8/Zroddoc-1.0.8-arm64.dmg"><strong>下载 macOS 安装包 · v1.0.8 · Apple Silicon</strong></a>
  &nbsp; · &nbsp; <a href="https://github.com/zxa1one/Zroddoc/releases/tag/v1.0.8">更新记录</a>
  &nbsp; · &nbsp; <a href="https://github.com/zxa1one/Zroddoc/issues">反馈问题</a>
</p>

<p align="center">
  <a href="https://github.com/zxa1one/Zroddoc/actions/workflows/ci.yml"><img src="https://github.com/zxa1one/Zroddoc/actions/workflows/ci.yml/badge.svg?branch=main" alt="macOS 和 Linux 构建与测试" /></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-202124.svg" alt="MIT License" /></a>
</p>

![Zroddoc 编辑一份观察报告，左侧为文档大纲，中间为批注和三线表，右侧为文档字体与文件检查结果](./docs/images/editor-overview.png)

## 下载与安装

1. 下载 [Zroddoc-1.0.8-arm64.dmg](https://github.com/zxa1one/Zroddoc/releases/download/v1.0.8/Zroddoc-1.0.8-arm64.dmg)。此安装包适用于 **Apple 芯片 Mac**，不含 Intel 版本。
2. 打开磁盘映像，将 **Zroddoc** 拖到「应用程序」。更新前请先保存文档并退出旧版。
3. 从「应用程序」启动，按 `⌘O` 选取文件，或将 `.docx`、`.docm` 拖到启动页。首次处理重要文档时，建议按 `⌘⇧S` 另存副本。

> **签名说明**　此版本使用本地临时签名（ad hoc），没有 Apple Developer ID 签名，也未经 Apple 公证。首次打开时，macOS 可能提示无法验证开发者。请核对下载来源和校验值。若设备要求公证签名，请遵循设备的安全策略。

<details>
<summary>校验下载文件（SHA-256）</summary>

将 [校验文件](https://github.com/zxa1one/Zroddoc/releases/download/v1.0.8/Zroddoc-1.0.8-arm64.dmg.sha256) 和 DMG 放在同一目录，保留原文件名。在该目录打开终端，运行以下命令。

```sh
shasum -a 256 -c Zroddoc-1.0.8-arm64.dmg.sha256
```

输出 `Zroddoc-1.0.8-arm64.dmg: OK` 表示文件与此版本发布的校验值一致。

</details>

## v1.0.8 更新

Zroddoc 换上了深蓝黑底、红色折纸 Z 的新图标。应用、安装镜像和仓库首页使用同一套图标。本次更新仅调整图标和版本信息，文档编辑与保存方式和 v1.0.7 一致。

## 使用亮点

- **改一处文字，保留周围格式。** 修复删除软换行、制表符时内容回弹，以及同一段内多处替换导致中间格式丢失的问题。跨段选中后可以切换加粗、斜体和下划线，取消中文输入时保留原选区。
- **处理多节报告。** 显示首页及奇偶页不同的页眉页脚、动态页码、目录前导点和参考文献悬挂缩进。长表格可按原文设置重复表头，导出 PDF 时各节保留独立纸张尺寸和方向。
- **找回正在写的文档。** 启动页可按文件名或路径搜索最近打开的文档，编辑时可用标签页切换文件。可单独收起左右侧栏，也可以切换到「只看内容」。
- **更可靠地保存和退出。** 查找框、批注框等输入框独立处理撤销与重做。保存前检查文件结构，写入失败时清理临时文件，退出前提示未保存的修改。

| 墨黑主题 · 启动页 | 只看内容 · 阅读模式 |
| :---: | :---: |
| ![墨黑主题下的打开文档、新建文档和常用位置](./docs/images/welcome-dark.jpg) | ![隐藏编辑控件并放大文档后的阅读模式](./docs/images/reading-mode.png) |

## 编辑与审阅

| 想做的事 | 可以怎么做 |
| --- | --- |
| 修改论文或报告 | 用标尺控制缩进和页边距，按节设置分栏和横竖版，插入目录、标题编号、题注与交叉引用。 |
| 调整图表布局 | 拖动表格列宽，合并、拆分单元格，应用三线表或无框线样式。图片可缩放并调整文字环绕。 |
| 和其他人一起改稿 | 在正文和表格中新建批注、回复或标为已解决。在「审阅」中逐条接受或拒绝修订，在「Diff」中查看尚未保存的改动。 |
| 检查字体替代 | 打开「体检 → 文档字体」，查看替代预览。可用「导入字体」选择有授权的 TTF、TTC、OTF 或 OTC 文件，在 macOS 字体册中确认安装。 |
| 切换外观 | 按 `⌘,` 选择跟随系统、素白或墨黑。界面外观不写入文档。 |

**常用快捷键**　`⌘N` 新建 · `⌘F` 查找与替换 · `⌘S` 保存 · `⌘⇧S` 另存副本 · `⌘P` 导出 PDF · `⌘⇧F` 只看内容

## 保存时会保留什么

Word 文档是由正文、样式、图片、页眉页脚等部件组成的压缩包。举例来说，修改一行正文时，Zroddoc 会在对应的 XML 中定位并修改文字，直接保留未改动的样式表和图片。插入图片、添加批注等操作会同步更新相关部件。

写入文件前，Zroddoc 会重新打开生成的压缩包，检查修改过的 XML 是否格式良好，并逐项核对 SHA-256。校验失败时中止写入。自动恢复快照可以在应用意外退出后帮助找回未保存的内容。

**兼容范围**

- 支持 `.docx` 和 `.docm`，不支持旧版二进制 `.doc` 或加密文档。保留未修改的 VBA 宏数据，不执行宏。
- 支持预览 Word 数学公式。图表、SmartArt 等复杂对象以保留原始数据为主。新批注仅支持正文和表格。
- 文件校验无法保证与 Windows 版 Word 逐页一致。缺失字体、浮动对象和复杂分节都可能影响换行或分页。交付定稿前，建议在接收方的 Word 环境复核，或附上 PDF 供对照。

## 从源码运行

使用 Node.js 20 或以上版本和 npm。持续集成使用 Node.js 22。桌面应用和 DMG 请在 macOS 上构建。

```sh
git clone https://github.com/zxa1one/Zroddoc.git
cd Zroddoc
npm ci
npm test
npm run typecheck
npm run build
npm --workspace=@intact-office/desktop run start
```

v1.0.8 包含 **29 个测试文件、172 项测试**。核心读写逻辑位于 [packages/core](./packages/core)，桌面界面和文件操作位于 [apps/desktop](./apps/desktop)。

<details>
<summary>打包 macOS 应用与自定义封面</summary>

在 Apple 芯片 Mac 上，运行以下命令可生成本地测试用的应用和磁盘映像。输出目录为 `apps/desktop/release/`。

```sh
unset ZRODDOC_COVERS_DIR
CSC_IDENTITY_AUTO_DISCOVERY=false npm run package:dmg
```

标准构建只含素白和墨黑主题。要制作个人版，可在打包前设置 `ZRODDOC_COVERS_DIR`，指向自备封面目录。请准备 7 张横向 JPG，文件名分别以 `01-`、`02-`、`04-`、`05-`、`06-`、`07-`、`08-` 开头，每个编号一张。建议使用 16∶9 图片，窗口比例不同会裁切边缘。图片会被打入应用，分发前请核对授权。

</details>

## 字体与许可

项目代码采用 [MIT 许可证](./LICENSE)。下列字体随应用离线提供，仅在应用内加载，各自遵循 SIL Open Font License 1.1。替代预览不会改写原文档里的字体名称。

| 原文档字体 | 替代预览 | 许可证 |
| --- | --- | --- |
| Calibri | [Carlito](https://github.com/google/fonts/tree/main/ofl/carlito) | [OFL](./apps/desktop/public/fonts/Carlito-LICENSE.txt) |
| 宋体 | [思源宋体 CN](https://github.com/adobe-fonts/source-han-serif) | [OFL](./apps/desktop/public/fonts/SourceHanSerif-LICENSE.txt) |
| 微软雅黑、黑体 | [思源黑体 CN](https://github.com/adobe-fonts/source-han-sans) | [OFL](./apps/desktop/public/fonts/SourceHanSans-LICENSE.txt) |
