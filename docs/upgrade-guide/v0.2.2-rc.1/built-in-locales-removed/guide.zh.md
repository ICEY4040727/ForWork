---
kind: upgrade-guide
description: "界面不再内置 ja、es、fr、de、ru 和 pt，回退到 en 或 zh。"
---

# 移除六个内置界面语言

[English](guide.md) | 中文

## 变更

Web 与 Desktop 界面现在只内置 `en` 和 `zh`。locale 插件不再注册 `ja`、`es`、`fr`、`de`、`ru` 和 `pt`，因此设置中只列出 English 和中文，浏览器或原生语言检测会跳过这些标签：系统语言为中文时选择 `zh`，其他系统选择 `en`。引用已移除语言的 `locale.preference` 会保留在 `$DSH_HOME/cordis.patch.yml` 中并解析为该回退值，而不是被清除；如果语言包之后注册该 id，它会重新生效。这六种语言的 Desktop、安装程序和 bundle 资源已删除。Client 插件仍可通过 `ctx.locale.addLanguage` 添加可选语言，并通过 `ctx.locale.register` 提供字典。

## 迁移

1. 若 profile 或 `$DSH_HOME/cordis.patch.yml` 将 `locale.preference` 设为某个已移除 id，删除该键以跟随系统检测；需要固定语言时改为 `en` 或 `zh`。
2. 若要保留已移除的语言，安装语言包：调用 `ctx.locale.addLanguage({ id: 'ja', label: '日本語', fallback: 'en' })` 并注册其拥有的命名空间；在内置命名空间由语言包补齐之前，它们继续显示英文。
3. 重新打开 设置 → 通用，确认语言行只列出 English 和中文（以及语言包提供的语言），界面文案和 `<html lang>` 符合预期回退，且语言包语言在重新加载后可显示并生效。
