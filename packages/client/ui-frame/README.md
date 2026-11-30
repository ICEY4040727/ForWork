---
description: "Desktop UI frame for the Web GUI: the frame package's browser plugin row, node-half entry, and the composition surface that surface panels mount into through slots; for maintainers wiring the frame row."
kind: "package-reference"
---

# @forwork/client-ui-frame

English | [中文](README.zh.md)

## Summary

This package is the desktop UI frame for the Web GUI: the composition surface that surface panels mount into through slots. It ships as a browser plugin row with a node-half entry and a `./client` bundle. The package currently registers nothing — no slot, component, store, or window-chrome seat — so mounting it leaves rendered output unchanged. Surface panels keep their existing mount seams because this package declares no slot composition.

## Table of Contents

- [Use this package](#use-this-package)
- [Understand the implementation](#understand-the-implementation)
- [Further Exploration](#further-exploration)
- [Model Experience](#model-experience)
- [Known Limitations and Deferred Work](#known-limitations-and-deferred-work)
- [Dev Note](#dev-note)

-----

<a id="use-this-package"></a>
## Use this package

Mount `@forwork/client-ui-frame` as an ordinary client row in a Web composition. The row loads the node half through the package entry and the browser half through `./client`; `dsh.client.platform` is `web`, and the row is not a stage-one prefetch row. The package takes no `Config` and exports only `apply` from each half.

The browser half registers no slot, so no component renders from this package. The frame's slot keys, layout regions, navigation surface, presentation store, and window-chrome seats are absent from the current package; panels such as the conversation and settings surfaces keep their existing mount seams.

-----

<a id="understand-the-implementation"></a>
## Understand the implementation

<details>
<summary>Implementation internals — click to expand</summary>

The package follows the two-entry client plugin pattern. `src/index.ts` is the node half: an empty `apply` lets the Loader mount the row without host-side behavior. `src/client/index.ts` is the browser half behind the `./client` export: an empty `apply` that registers nothing. `tsdown.config.ts` calls the shared `clientBundle` preset, which emits `lib/index.js` for the node half and `lib/client.js` for the browser factory from the compiled `lib/types` tree.

</details>

-----

<a id="further-exploration"></a>
## Further Exploration

These pages cover the plugin loading model, the slots a frame composes, and the current shell.

- [Client package map](../README.md) — the browser packages adjacent to this frame.
- [ui-layout](../ui-layout/README.md) — the current three-column shell and its layout service.
- [Slots reference](../../../docs/subsystems/slots.md) — slot declarations, children, and rendering rules.
- [Web client architecture](../../../docs/subsystems/web-client.md) — how browser plugin rows load and register slots.

-----

<a id="model-experience"></a>
## Model Experience

### Frame composition

#### What the model sees

Nothing. The browser half exports only `apply` and registers no prompt section, tool schema, or model-visible input.

#### Token effect

None. The package sends no provider request and contributes no text to any request another package assembles.

#### KV Cache effect

No invalidation. No request carries content from this package, so it cannot change a reusable prefix or evict a provider cache entry.

## Known Limitations and Deferred Work

<a id="known-limitations-and-deferred-work"></a>

These limits define the current frame package surface.

- **No frame surface yet** — the package registers no slot, component, store, or window-chrome seat, so mounting it changes no rendered output.
- **No durable state or configuration** — the package declares no `Config`, settings namespace, or store; nothing it owns survives a reload.
- **No published slot keys** — other packages keep their existing mount seams because the frame's region and navigation keys are not declared.

<a id="dev-note"></a>
### Dev Note

<details>
<summary>Working context for maintainers — click to expand</summary>

None.

</details>
