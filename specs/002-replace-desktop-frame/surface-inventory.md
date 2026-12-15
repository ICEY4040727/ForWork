# Shipped Surface Inventory (FR-010a)

Status: Resolved inventory for the new-frame design (FR-010a, task T004). Every seat below was read from the current (old-frame) registration on 2026-11-19; no **verify** row remains.

This file is the authoritative historical enumeration of previously shipped surfaces referenced by FR-003 and SC-001. The "Product surfaces" section lists 50 `ui-*` packages which, together with the `locale` (`client-locale`) Settings row noted under Infrastructure, form the **51 inventoried product surfaces** (`25 P0 Core Office + 8 P1 Contextual + 15 P1 Advanced = 48 retained` + `3 Excluded` in the table: `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`), alongside `@forwork/client-ui-plugin-market` listed separately under `Removed` (**4 excluded surfaces in total**). Target tiering and new-frame seats are governed by [`parity-checklist.md`](parity-checklist.md) and [`ia-design.md`](ia-design.md) §5.

Sources: `packages/client/*/src` scanned for `ctx.slots.register(`, `ctx.slots.registerFactory(`, `ctx.slots.inject(`, and the registration `name` values; package READMEs where a role was ambiguous. Slot names are grouped with the package that owns or registers them; a package can both declare a slot and fill another package's slot.

## Old frame (replaced, then deleted)

| Package | Role | Current seat |
|---------|------|--------------|
| `@forwork/client-ui-layout` | Three-column `AppFrame`, edge-column widths, `ctx.layout`, window-chrome seats, theme presenter | renders `root`; declares `sidebar`, `main` (keyed), `rightbar`, `shell.leading`, `shell.bottom`, `shell.overlay` |
| `@forwork/client-ui-sidebar` | Navigation shell (brand, New Session, collapse, panel list, settings foot) | occupies `sidebar`; declares `sidebar.panel.icon` factory and `sidebar.brand.mark`, `sidebar.brand.name`, `sidebar.toggle.badge`, `sidebar.panellist.actions`, `sidebar.workspaces`, `sidebar.settings`, `sidebar.footer.action`; registers the `shell.leading` window-chrome control |
| `@forwork/client-ui-sidebar-right` | Right-column docking surface per session | occupies `rightbar`; declares `rightbar.session`, whose children declare `sidebar.right.pane.tab` and `.title`; registers the guide tab and title, `conversation.session.header.corner`, and `contextMenu.content` key `tab` |

`@forwork/client-ui-dockkit` registers no slots. It is the split-tree engine behind the old right column; it is dropped and deleted with the old frame (`ia-design.md` §11).

## Removed

| Package | Role | Disposition |
|---------|------|-------------|
| `@forwork/client-ui-plugin-market` | Plugin marketplace surface | Out of scope; removed (FR-009). `ui-plugin-manager` (installed-plugin management) is **preserved**. |

## Product surfaces (50 `ui-*` + `client-locale` = 51 rows; tiered disposition in `parity-checklist.md`)

### Conversation core and its embedded surfaces

| Package | Role | Current seat |
|---------|------|--------------|
| `ui-conversation` | Agent conversation | `main` key `conversation`; declares `main.conversation`, `conversation.content`, `conversation.session`, `conversation.header`, `conversation.session.header`, `conversation.composer.bar`; registers the `conversation.input.dock` built-ins `todo` and `queue` |
| `ui-chat` | Chat transcript rendering | `conversation.view` id `chat`; `conversation.chat.flow`; `conversation.chat.node` keys `user`, `steering`, `context`, `turn-trigger`, `system-prompt`, `assistant-step`, `command`, `manual-compaction`, `compaction`, `model-retry`, `turn-error`, `turn-max-tokens`, `turn-process`, `turn-tail`, `unknown`; `conversation.chat.reasoning.content` / `.body`, `conversation.chat.user.content`, `conversation.composer.dock` ids `activity` / `usage`, `conversation.approval.detail`, `shell.overlay` id `chat.quota-notice`, `settings.general.item` display rows |
| `ui-tool` | Tool call rendering | `conversation.chat.node` key `tool-call`; declares `tool.call.toolview`; the read-image row declares `tool.call.images`; registers toolview keys `bash`, `read`, `edit`, `write`, `apply_patch`, `grep`, `glob`, `web_search`, `web_fetch`, `todo_write`, `ask_user_question`, plus the details fallback rows |
| `ui-trajectory` | Trajectory view | `conversation.view` id `trajectory`; declares `conversation.trajectory.images` |
| `ui-message-feedback` | Assistant message feedback | `conversation.chat.assistant-actions` id `feedback`; `conversation.input.overlay` id `feedback-dialog`; `/feedback` command decoration |
| `ui-attachment` | Image/attachment gallery | `conversation.images.content` factory, `conversation.input.attachments`, `conversation.chat.message.images`, `conversation.chat.user.images`, `conversation.trajectory.images`, `tool.call.images` |
| `ui-approval` | Approval cards | `conversation.approval.card`; `conversation.composer` chain entry |
| `ui-user-questions` | Agent user questions | `conversation.composer` chain entry, `conversation.chat.node` key `question-reply`; declares `conversation.plan-review.actions` |
| `ui-model-selection` | Model picker | `conversation.input.model`; declares `conversation.input.model.label` (single) and `conversation.input.model.options` (list) |
| `ui-permission-presets` | Permission preset picker | `conversation.input.permission`; `settings.general.item` id `permission` |
| `ui-input-trigger` | Composer triggers | `conversation.input.overlay` id `slash-menu` |
| `ui-reference` | File/folder references | `conversation.user.text.node` keys `file`, `folder` |
| `ui-skill` | Skill picker | `conversation.user.text.node` key `skill`; `tool.call.toolview` key `skill` |
| `ui-goal` | Session goal | `conversation.user.text.node` key `command`, `conversation.chat.node` key `command-input`, `conversation.input.dock` id `goal` |
| `ui-agent-preset` | Agent preset picker | `conversation.hero.agentPreset`, `conversation.session.header.actions` id `agent-preset`, `plugins.add.actions` id `create-plugin`, `settings.section` id `agent-presets` |
| `ui-agent-team` | Team surface | `conversation.chat.commandview` key `team`, `conversation.input.model.options` id `agent-team`, `conversation.session.header.actions.subagent.footer` id `agent-team`, `shell.overlay` id `agent-team.disable` |
| `ui-subagent` | Subagent tree | `conversation.session.header.lineage`, `conversation.session.header.actions` id `subagent-catalog`, `conversation.composer` chain entry, `sidebar.right.pane.tab` key `@forwork/client-ui-subagent`, `sidebar.chat.conversation` |
| `ui-deliverables` | Turn deliverables | `conversation.chat.turnTail` id `@forwork/client-ui-deliverables` (declares `deliverables.file.actions`); `tool.call.toolview` key `present`; `sidebar.right.pane.tab` key `@forwork/client-ui-deliverables` (declares `deliverables.review.file.actions`) |
| `ui-jobs` | Background jobs | `conversation.session.header.actions` id `job-list` |
| `ui-plan` | Plan view | `conversation.chat.turnTail` id `@forwork/client-ui-plan`, `conversation.plan-review.actions`, `conversation.input.plan`, `sidebar.right.pane.tab` and `.title` key `@forwork/client-ui-plan` |
| `ui-schedule` | Scheduled follow-ups | `main` key `schedules`; `sidebar.panellist` id `schedules`; `sidebar.right.pane.tab` and `.title` key `@forwork/client-ui-schedule/task`; `conversation.chat.turnTail` id `schedule-created`; `conversation.session.header.utilities` id `schedule-catalog`; `sidebar.session.row.leading` id `schedule-mark`; `sidebar.session.row.hover` id `schedule-tasks`; `shell.overlay` id `schedule.delete-toast` |
| `ui-secret-mask` | Secret masking | `conversation.user.text.node` key `secret` |

### Workspace and navigation surfaces

| Package | Role | Current seat |
|---------|------|--------------|
| `ui-workspace` | Workspace/session browser | `sidebar.workspaces`; `sidebar.workspaces.session.row.action` ids `archive`, `pin`; `contextMenu.content` key `session`; `contextMenu.icon`; `conversation.hero.workspace`; `shell.overlay` ids `workspace.session-rename`, `workspace.session-archive`, `workspace.row-toast`; `workspace.toast` keys and `workspace.toast.content` factory |
| `ui-entry-customization` | Panel entry customization | `sidebar.panellist.actions` id `entry-customization`; `conversation.session.header.views.actions` id `entry-customization`; `sidebar.right.tab.guide.actions` id `entry-customization` |
| `ui-directory-picker-browse` | Directory picker (browse) | `conversation.hero.workspace.directoryFlow`; `sidebar.workspaces.directoryFlow` |
| `ui-directory-picker-native` | Directory picker (native) | `conversation.hero.workspace.directoryFlow`; `sidebar.workspaces.directoryFlow` |
| `ui-commands` | Command palette | `conversation.input.overlay` id `command-popup` |
| `ui-context-menu` | Context menus | `contextMenu.button` factory; `shell.overlay` id `context-menu` (declares `contextMenu.content` and `contextMenu.icon`) |
| `ui-shortcuts` | Shortcut reference panel | `settings.general.item` id `shortcuts`; `shell.overlay` id `shortcuts` |

### Right-side / pane surfaces (old frame)

| Package | Role | Current seat |
|---------|------|--------------|
| `ui-office-editor` | `.docx`/`.xlsx` editing | `sidebar.right.pane.tab` key `@forwork/client-ui-office-editor`; `sidebar.right.pane.tab.title` same key |
| `ui-sidebar-files` | Files view | `sidebar.files.tree`, `sidebar.files.navigator`, `sidebar.files.navigator.toggle` factories; `sidebar.right.pane.tab` and `.title` key `@forwork/client-ui-sidebar-files`; declares `sidebar.right.tab.files.actions` |
| `ui-sidebar-browser` | Browser view | `sidebar.right.pane.tab` key `@forwork/client-ui-sidebar-browser`; `sidebar.right.pane.tab.title` same key |
| `ui-sidebar-documentpreview` | Document preview | `sidebar.right.pane.tab` and `.title` key `@forwork/client-ui-sidebar-documentpreview`; body keys under `sidebar.right.tab.document` for text, markdown, code, HTML, image, PDF, and office documents; `sidebar.right.tab.document.action` and `sidebar.right.tab.document.office.pdf` |
| `ui-sidebar-terminal` | Terminal | `sidebar.right.tab.guide.entry`; `sidebar.right.pane.tab` and `.title` keyed per terminal instance |
| `ui-open-in-app` | Open-in-app actions | `shell.overlay` id `open-in-app.toast`; `contextMenu.icon` keys; `sidebar.right.tab.files.actions`; `sidebar.right.tab.document.actions`; `sidebar.right.tab.document.unpreviewable`; `deliverables.file.actions`; `deliverables.review.file.actions` |
| `ui-file-actions` | File actions | `contextMenu.icon` keys `file-actions.copy`, `file-actions.download`, `file-actions.save`; menu bodies register through `ctx.contextMenus` |
| `ui-file-drag` | File drag feedback | `shell.overlay` id `file-drag.feedback` |

### Settings

| Package | Role | Current seat |
|---------|------|--------------|
| `ui-settings-general` | Settings shell and General prefs | `sidebar.settings` (modal root; declares `settings.launcher`, `settings.trigger`, `settings.header`, `settings.action`, `settings.close`, `settings.section`, `settings.section.icon`, `settings.onboarding`); `settings.trigger`, `settings.header`, `settings.action` id `open-document`, `settings.close`, `settings.section` id `general`; `sidebar.toggle.badge`; `shell.overlay` id `host-release-change` |
| `ui-settings-account` | Account | `settings.section` id `account`; `settings.launcher`; `settings.models.sign-in`; `shell.quota-notice`; `shell.overlay` ids `desktop-onboarding`, `account.platform-page` |
| `ui-settings-agent-loop` | Agent loop | `plugins.item` id `agent-loop` |
| `ui-settings-models` | Models | `settings.section` id `models` (declares `settings.models.footer`); `settings.onboarding` ids `welcome-notice`, `deepseek-official` (declares `settings.models.sign-in`) |
| `ui-settings-plugins` | Plugins | `settings.section` id `plugins` (declares `settings.plugins.tab`) |
| `ui-settings-plugin-inventory` | Plugin inventory | `settings.plugins.tab` id `all` |
| `ui-settings-session-log` | Session log | `settings.general.item` id `session-log-deepseek`; `shell.overlay` id `session-log-upload-toast` |
| `ui-settings-shell` | Shell executor settings card | `plugins.item` id `shell` |
| `ui-settings-subagent` | Subagent prefs | `plugins.item` id `subagent` |
| `ui-settings-web-search` | Web search | `plugins.item` id `web-search` |

### Other panels

| Package | Role | Current seat |
|---------|------|--------------|
| `ui-plugin-manager` | Installed-plugin management | `main` key `plugins`; `sidebar.panellist` id `plugins`; `shell.overlay` id `plugin-manager.refresh-toast` |
| `ui-workflow-run` | Workflow runs | `conversation.chat.node` key `workflow-run` |
| `ui-brand-official` | Official brand mark | `sidebar.brand.mark`, `sidebar.brand.name` (official build profile only) |

## Infrastructure (not product surfaces; kept)

`connection`, `file-upload`, `hmr`, `locale`, `modules`, `product-analytics`, `resources`, `shortcuts`, `store`, `ui-primitives`, `ui-renderer`, `ui-session`, `ui-settings`, `ui-slots`, `ui-theme`, `web`.

- `locale` contributes one product-visible Settings row (`settings.general.item` id `language`); `ui-theme` contributes `settings.general.item` ids `appearance` and `font-size` plus the token and theme machinery.
- locale provides the typed en/zh dictionaries and the Settings → General → Language row; the new frame keeps the row reachable in the Settings modal (`frame.overlay`) and adds its own en+zh frame copy (T014).
- `ui-settings` renders no interface. It provides shared configuration forms, the settings schema service, and the `settings.describe` mirror, and declares the `settings.*` slot map that `ui-settings-general` renders.
- `ui-session` renders no interface. It provides the Session root hooks and installs the `session` slot scope consumed by every session-scoped surface.
- `ui-renderer` and `ui-slots` are the slot engine; `ui-primitives` is the shared component catalog; `connection`, `file-upload`, `hmr`, `modules`, `product-analytics`, `resources`, `shortcuts`, `store`, and `web` are data or build infrastructure.

## Design-time follow-ups

- New-frame seats are listed per surface in `parity-checklist.md`; this table records each surface's old-frame seat and is an input, not a constraint.
- `ui-dockkit`: dropped and deleted with the old frame (`ia-design.md` §11).
- Keep `ui-session` and `ui-settings` unchanged as engine and domain-base packages; they survive the frame replacement without a seat of their own.
