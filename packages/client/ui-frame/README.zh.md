---
description: "Web GUI 的桌面 UI 框架：框架包的浏览器插件行、node 半入口，以及各界面面板通过 slot 挂载的组合界面；供接线框架行的维护者阅读。"
kind: "package-reference"
---

# @forwork/client-ui-frame

[English](README.md) | 中文

## 概述

本包是 Web GUI 的桌面 UI 框架：各界面面板通过 slot 挂载的组合界面。它以浏览器插件行发布，包含 node 半入口与 `./client` 包。当前包不注册任何内容——没有 slot、组件、store 或窗口外壳座位——因此挂载它不会改变渲染输出。由于本包尚未声明 slot 组合，各界面面板继续沿用现有的挂载方式。

## 目录

- [使用本包](#use-this-package)
- [理解实现](#understand-the-implementation)
- [进一步探索](#further-exploration)
- [模型体验](#model-experience)
- [已知限制与延期工作](#known-limitations-and-deferred-work)
- [开发备注](#dev-note)

-----

<a id="use-this-package"></a>
## 使用本包

在 Web 组合中把 `@forwork/client-ui-frame` 作为普通客户端行挂载。该行通过包入口加载 node 半，并通过 `./client` 加载浏览器半；`dsh.client.platform` 为 `web`，且该行不是第一阶段预取行。本包不接受 `Config`，两个半各只导出 `apply`。

浏览器半不注册任何 slot，因此本包不渲染任何组件。当前包中没有框架的 slot 键、布局区域、导航界面、呈现 store 或窗口外壳座位；对话与设置等面板继续沿用现有的挂载方式。

-----

<a id="understand-the-implementation"></a>
## 理解实现

<details>
<summary>实现细节——点击展开</summary>

本包遵循双入口客户端插件模式。`src/index.ts` 是 node 半：空的 `apply` 让 Loader 在不带宿主行为的情况下挂载该行。`src/client/index.ts` 是 `./client` 导出背后的浏览器半：空的 `apply`，不注册任何内容。`tsdown.config.ts` 调用共享的 `clientBundle` 预设，从编译后的 `lib/types` 树生成 node 半的 `lib/index.js` 与浏览器工厂的 `lib/client.js`。

</details>

-----

<a id="further-exploration"></a>
## 进一步探索

以下页面覆盖插件加载模型、框架组合使用的 slot，以及当前外壳。

- [客户端包地图](../README.zh.md)——与本框架相邻的浏览器包。
- [ui-layout](../ui-layout/README.zh.md)——当前的三栏外壳及其布局服务。
- [Slots 参考](../../../docs/subsystems/slots.zh.md)——slot 声明、子项与渲染规则。
- [Web 客户端架构](../../../docs/subsystems/web-client.zh.md)——浏览器插件行如何加载并注册 slot。

-----

<a id="model-experience"></a>
## 模型体验

### 框架组合

#### 模型看到什么

无。浏览器半只导出 `apply`，不注册提示段、工具 schema 或任何模型可见输入。

#### Token 影响

无。本包不发送 provider 请求，也不向其他包组装的任务请求贡献文本。

#### KV Cache 影响

不会失效。没有任何请求携带本包的内容，因此它不能改变可复用前缀，也不能驱逐 provider 缓存条目。

## 已知限制与延期工作

<a id="known-limitations-and-deferred-work"></a>

这些限制定义当前框架包的界面。

- **尚无框架界面**——本包不注册 slot、组件、store 或窗口外壳座位，因此挂载它不会改变渲染输出。
- **没有持久状态或配置**——本包不声明 `Config`、设置命名空间或 store；它拥有的内容不会跨刷新保留。
- **没有已发布的 slot 键**——由于框架的区域与导航键尚未声明，其他包继续沿用现有的挂载方式。

<a id="dev-note"></a>
### 开发备注

<details>
<summary>维护者的工作上下文——点击展开</summary>

无。

</details>
