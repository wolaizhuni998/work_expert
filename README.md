# AI Office 0.3.0 Alpha

新版以聊天为中心：支持自由群聊、独立私聊、会话搜索与筛选、表情输入，以及“灵感碰撞 / 一起写点东西 / 把想法变成行动”三种内置工作流。普通聊天不生成审批；选择工作流并发送主题后才进行协作与总结。Enter 发送，Shift + Enter 换行。

AI 伙伴页点击“发消息”进入私聊，左上角 + 创建群聊；背景可留空。右上角工作台查看任务和团队决策。已有 0.1 数据继续保留，旧项目作为群聊显示。

新增能力中心：MCP 服务、Skill 导入、本地插件包、每位 AI 的能力授权与群内职责覆盖。配置方法见 [能力使用指南](../CAPABILITIES_GUIDE.md)。公司组织的完整目标见 [扩展体系](../EXTENSIONS_DESIGN.md)。

本地运行的 Windows 多 AI 项目办公室。当前提供第一版可运行实现，后续完整产品目标见上级目录的设计文档。

## 直接运行

打开 `release/AI-Office-win32-x64/AI-Office.exe`。请保留该目录中的所有文件，不能只复制 exe。此包为未签名的 Windows x64 测试版，无需安装 Node.js。

第一次打开会创建一个示例项目和三名模拟成员。模拟回复为固定示例，带“模拟”标记，无需联网、不会产生 API 费用。

## 使用自己的模型

1. 左侧选择“模型连接”→“添加连接”。
2. 填写名称、Base URL、模型 ID 与 API Key。例如 Base URL 填写到 `/v1`，程序追加 `/chat/completions`；不要填写完整 chat/completions 路径。
3. 保存后点击“测试连接”。测试会发送一条真实请求，可能产生少量费用。
4. 在“AI 伙伴”编辑成员，将其绑定到刚保存的连接；每个成员可选择不同连接。
5. 在群聊顶部点击伙伴人数，选择参与者。
6. 默认自由聊天；选择工作流进行提案、审查与总结，也可以指定伙伴或独立私聊。

兼容 Chat Completions 流式接口；支持 HTTPS 云端端点和 localhost/127.0.0.1 的 HTTP 本地服务。工具调用使用兼容 Chat Completions 的非流式 tools 协议；专用供应商协议、图片与 OAuth 未实现。各供应商的兼容行为仍需实际验证。

## 当前已实现

- Windows Electron 独立桌面窗口，React 中文界面。
- 创建与切换项目；成员库、角色说明、项目成员配置。
- 多 API 连接与模型绑定、测试连接、系统加密密钥保存。
- 本地模拟回复、真实接口流式回复、明确的失败/部分完成状态。
- 指定成员回答，以及有限步骤的圆桌讨论；最多 6 位参与者、同时最多 2 个生成请求。
- 调用次数硬上限；全局同一时间仅运行一次讨论；停止会取消在途请求。
- 团队总结生成待确认决策；批准/驳回；批准内容进入后续讨论上下文。
- 手工创建任务、负责人、交付物文本和状态流转；从消息/结论创建任务。
- SQLite 保存与重启恢复，异常中断标记为 interrupted/partial。
- 无凭据的项目记录 JSON 导出。

## 已知边界

- 这是开发 Alpha，尚未达到完整设计文档的 M0–M4 发布目标。
- 已支持授权后的 MCP 工具执行；定时会议、自动任务执行、依赖关系、自动验收和内置文件知识检索尚未实现。
- “停止”为取消；暂停后从原阶段继续未实现，需重新发起讨论。
- 当前限额按调用次数控制，费用预算和可靠金额估算尚未实现。调用上限为本次窗口设置，重启恢复默认值。
- API 测试请求仅显示连接结果；当前其 Token 明细记为未知。服务商未返回用量时不会推测精确值。
- 历史消息与已批准结论采用有限窗口，不等同于完整项目记忆；输入过长仍可能触发供应商上下文限制。
- 项目/成员删除、项目归档、导出后重新导入、数据库版本升级工具尚未实现。
- Alpha 使用 SQLite 中的版本化状态快照及独立密钥表；规模扩大前将迁移到架构文档中的实体表与事件增量同步。
- 本地数据目录可在“用量与设置”查看；云端模型会收到选定的项目上下文。系统加密不防御同一系统用户下的恶意程序。

## 本地开发

已验证 Node.js 24.18.0、Electron 45.3.2（内置 Node.js 24.22.2）。依赖由 package-lock.json 锁定。

```powershell
npm ci
npx install-electron --no
npm run build
npm start
```

如官方下载连接失败，可在当前 PowerShell 会话设置镜像后安装；下载由 Electron 包内校验和校验：

```powershell
$env:ELECTRON_MIRROR = 'https://npmmirror.com/mirrors/electron/'
npx install-electron --no
```

```powershell
npm test
npm run test:desktop
npm run test:social
npm run test:extensions
npm run package
```

测试先运行 build；桌面测试会短暂打开真实 Electron 窗口，使用隔离的数据目录与本地 HTTP 夹具，不调用外部付费 API。测试数据和截图位于 test-results，不进入分发包。

## 代码入口

| 文件 | 职责 |
| --- | --- |
| electron/main.ts | 窗口、安全边界、IPC 用例和加密凭据 |
| electron/engine.ts | 并行提案、审查、总结、取消和调用限额 |
| electron/provider.ts | 兼容 API 与流式协议解析 |
| electron/store.ts | SQLite 状态和密钥密文 |
| electron/mcp.ts / extensions.ts / imports.ts | MCP 执行、授权审批、插件与 Skill 导入 |
| src/Capabilities.tsx | 能力中心、授权与工具调用卡片 |
| electron/domain.ts | 领域类型与默认数据 |
| src/main.tsx / style.css | 桌面界面和交互 |
| tests | 核心测试、桌面端到端测试 |
| scripts/package.mjs | 最小文件集打包，排除测试数据和密钥 |

安全实现参考 [Electron 安全指南](https://www.electronjs.org/docs/latest/tutorial/security) 与 [safeStorage 文档](https://www.electronjs.org/docs/latest/api/safe-storage)。当前使用隔离渲染、沙箱、受限 IPC、请求来源验证及异步系统加密。
