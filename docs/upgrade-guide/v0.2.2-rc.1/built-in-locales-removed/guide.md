---
kind: upgrade-guide
description: "The ja, es, fr, de, ru, and pt UI locales are no longer built in, so the UI falls back to en or zh."
---

# Six built-in UI locales are removed

English | [中文](guide.zh.md)

## Change

The Web and Desktop UI now ship only `en` and `zh`. The locale plugin no longer registers `ja`, `es`, `fr`, `de`, `ru`, or `pt`, so Settings lists only English and 中文, and browser or native language detection skips those tags: a Chinese system language selects `zh`, and any other system selects `en`. A stored `locale.preference` naming a removed locale stays in `$DSH_HOME/cordis.patch.yml` and resolves to that fallback instead of being cleared; it becomes active again if a language pack later registers that id. Desktop, installer, and bundle locale resources for the six languages are deleted. Client plugins still add selectable locales through `ctx.locale.addLanguage`, and their dictionaries through `ctx.locale.register`.

## Migration

1. Where a profile or `$DSH_HOME/cordis.patch.yml` sets `locale.preference` to one of the removed ids, delete the key to follow OS detection, or replace it with `en` or `zh` when one language must stay fixed.
2. To keep a removed language, install a language pack that calls `ctx.locale.addLanguage({ id: 'ja', label: '日本語', fallback: 'en' })` and registers the namespaces it owns; built-in namespaces keep rendering English until the pack supplies their dictionaries.
3. Reopen Settings → General and confirm the Language row lists only English and 中文 (plus pack-provided languages), the copy and `<html lang>` follow the expected fallback, and a pack locale appears and applies after reload.
