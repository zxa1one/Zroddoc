# IntactOffice

> 专为 macOS 打造的 **60/120 FPS 外科手术式无损 Office（`.docx`）开源编辑器**——在 Mac 上丝滑查看与修改，发回 Windows Microsoft Word **零格式破坏**。

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)

## 为什么做 IntactOffice？

在 macOS 上处理 Windows 发来的 Word（`.docx`）文档一直存在两难：
- **Pages / LibreOffice**：打开时会把原文件翻译成自己的内部模型，保存导出后页数、表格、公式、页眉页脚和微软私有扩展经常跑版；
- **传统套壳办公软件**：在 Mac 触控板上容易掉帧、卡顿、启动沉重。

**IntactOffice** 选择了第三条路——**Surgical OOXML Patching（外科手术式局部 XML 修补）**：
- **逐字节透传未改动组件**：样式表（`styles.xml`）、主题、图片、页眉页脚、图表、SmartArt、数学公式（OMML）、脚注批注、甚至 VBA 宏（`vbaProject.bin`）在保存时 **一字节都不改**（自动做 SHA-256 校验）；
- **精确字符区间补丁**：就算在修改过的 `word/document.xml` 里，也不做全量 XML 反序列化重建，而是只替换你动过的 `<w:t>` 文本区间，原段落的 `<w:rPr>`、`<w:pPr>`、`w14:paraId` 和受保护公式/图片全部原样保留；
- **原生 60/120 FPS 滚动体验**：纯 macOS 原生合成滚动，无 20 FPS 锁帧，无触控板微滚动吞帧。

## v0.1 核心特性（Word `.docx` 专精版）

- **丝滑浏览与大纲导航**：自动按 Word `Heading 1–6` / `outlineLvl` 生成大纲目录，真实还原 A4/Letter 纸张比例、页眉页脚、表格合并（`gridSpan` / `vMerge`）、底纹与内嵌图片。
- **多 Run 样式无损编辑**：采用最小前缀/后缀 Diff 映射，修改局部文字时自动保留原加粗、颜色、字体与超链接。
- **微软 Word 原生修订模式（Track Changes）**：一键开关，直接写入标准 `<w:del>` / `<w:ins>` 红线修订标签，发回 Windows Word 可直接审阅接受/拒绝。
- **表格无损编辑与克隆行**：修改任意单元格或一键克隆整行（100% 继承原列宽、边框、底纹与字体样式），并自动保护含纵向合并（`vMerge`）的行。
- **查找与无损全局替换（`⌘F`）**：支持正文、表格、页眉页脚一键替换（可配合修订模式生成红线）。
- **右侧无损体检与实时 Diff 面板**：
  - 实时列出每处改前/改后对比，支持撤销/重做/一键还原；
  - 自动检测文档用到的 **Windows 字体在本机 Mac 的缺失情况**（保存仍保留原字体定义）；
  - 每次保存输出 **ZIP 逐条目 SHA-256 + XML 合法性校验报告**，原子写盘防止断电损坏原文件。

## 保存启用宏的 Word 文档

打开 `.docm` 后，保存、另存为和自动备份都会保留 `.docm` 格式。IntactOffice 保留文档里的 VBA 项目，不运行或编辑宏。

如果旧副本的扩展名是 `.docx`，但内部声明了启用宏的 Word 格式或包含 VBA 项目，按 ⌘S 会打开“另存为”，建议保存一份 `.docm` 副本。手动输入冲突的 Word 后缀时，程序会修正后缀。若修正后遇到同名文件，会先询问是否替换。

## 保存后撤销和重做

同一标签页内，保存和另存为都会保留最近 100 步编辑记录。按 ⌘Z 撤销，按 ⇧⌘Z 重做。回到最近一次成功保存的版本时，未保存标记会消失。撤销后另作修改会清除原来的重做记录。

右侧 Diff 面板以最近保存的版本为准。“全部还原”也可以撤销。关闭标签页后，编辑记录随之清除。

## 找回未保存的文档

编辑停顿约 2 秒后，桌面端会在本机备份文档，包含光标所在段落已输入的文字。持续输入时每 30 秒尝试备份一次。异常退出后只能找回最近一次成功备份的内容。

重新启动时可选择“恢复副本”“稍后”或“移到废纸篓”。选“稍后”会保留备份，可通过“文件 → 恢复未保存的文档…”再次打开。恢复的文档需要另存为。成功保存或明确放弃修改后，对应备份会被清除。

## 架构设计

```text
IntactOffice/
├── packages/core/     # @intact-office/core — 零重依赖纯 TypeScript 无损 OOXML 引擎（可独立复用）
│   ├── src/xml/       # 字符区间级 Surgical XML 解析器、校验器、补丁器
│   ├── src/zip/       # 字节透传 ZIP 读写与 SHA-256 完整性审计
│   └── src/docx/      # DOCX 样式/编号/表格解析、无损修补、Track Changes、内置示例生成器
└── apps/desktop/      # Electron + React + TypeScript macOS 桌面应用
```

## 快速开始

```bash
npm install
npm test          # 运行无损往返校验和桌面端恢复测试
npm run build     # 构建 core 引擎与 desktop 桌面端
npm --workspace=@intact-office/desktop run start   # 启动 IntactOffice 桌面端
```

## Roadmap

- [x] **v0.1**：Word（`.docx`）外科手术式无损编辑、原生 Track Changes、表格克隆行、Windows 字体体检与 SHA-256 保存校验
- [ ] **v0.2**：Excel（`.xlsx`）外科手术式无损编辑（保留 `styles.xml` / 透视表 / 图表 / 宏，接入 HyperFormula 本地重算与 `fullCalcOnLoad="1"`）
- [ ] **v0.3**：可选本地 AI 侧边栏（BYOK，通过安全结构化工具链批量改文档/改表，预览 Diff 后一键写入）

## License

[MIT](./LICENSE)
