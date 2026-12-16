# Template: upgrade-guide

Use this template for `docs/upgrade-guide/v<version>/<item>/guide.md` when documenting an externally perceptible breaking change (the upstream `dsh-create-upgrade-guide` skill was retired).

## Frontmatter

```yaml
---
kind: upgrade-guide
description: "The externally perceptible surface that breaks and what replaces it."
---
```

## Skeleton

````markdown
# <Specific break, for example: `--profile` replaces `--preset`>

English | [中文](guide.zh.md)

## Change

State the old and new behavior of the surface and who observes it.

## Migration

1. Name the exact file, key, command, or symbol to change, with a before/after snippet when it is shorter than prose.
2. State how to confirm the migration worked.
````
