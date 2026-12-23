# Architecture and source tree

Mokrew applies the [Seed · Growth · Tree architecture](https://github.com/isJDongYa/seed-growth-tree) to a workspace shared by desktop, web and terminal clients. The architecture repository defines the model. This page maps it to Mokrew.

## From startup to a running workspace

**Seed** handles startup and authorization. **Growth** components declare what they offer and need through **Traits**. A **Bond** connects compatible capabilities after checks and authorization. **Tree** manages the running composition and its lifecycle.

## Find the code

| Area | Start here |
| --- | --- |
| Composition and lifecycle | `tree.json`, `packages/seed`, `packages/tree` |
| Contracts and extensions | `packages/trait`, `packages/contracts`, `packages/growth` |
| Desktop and web | `packages/growth.desktop`, `packages/growth.web` |
| System terminals | `packages/growth.cli`, `packages/growth.tui` |
| Office editing | `packages/document` and the `packages/growth.document.*` packages |
| Behavioral checks | `tests` |

To trace a capability, read its declaration, find the Trait it exposes and follow the consumer. To add a new capability, start with a [third-party Growth](../growth/create.md).

## Design references

Read [the architecture overview](https://github.com/isJDongYa/seed-growth-tree/blob/main/01-architecture.md), [Growth, Trait and Bond](https://github.com/isJDongYa/seed-growth-tree/blob/main/03-growth-trait-bond.md) and [Tree lifecycle](https://github.com/isJDongYa/seed-growth-tree/blob/main/04-tree-lifecycle.md) for the full definitions.
