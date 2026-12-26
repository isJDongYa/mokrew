# Architecture and design

Mokrew uses the **Seed · Growth · Tree** architecture. Developers can build and test one capability independently. The person using it decides which host runs it, which version to enable and what resources it can access.

## Three roles in a text statistics tool

Suppose an agent needs to count characters and lines, and you want the same calculation in a system terminal. You only need to implement the counting rule once.

| Role | Responsibility in Mokrew | In this example |
| --- | --- | --- |
| Seed | Starts the application locally, verifies authorization and confirms which changes take effect. | Before adopting an update, the runtime checks the extension contents and approval. |
| Growth | Provides a capability and declares what it offers and what it needs. | `text.stats` implements the counting rule and exposes the same `measure` operation to the CLI and agents. |
| Tree | Assembles the selected components into an independently runnable application. | You can enable the tool in your local Mokrew installation and keep the remote host’s configuration unchanged. |

A Growth can itself consist of other Growths. Sessions, office engines and terminals have separate implementations in Mokrew. For the statistics tool, focus on the input, output and ways to call it.

## How components collaborate

A **Trait** defines a contract between caller and provider. The statistics extension provides version 1 of `text.stats.api` with the operation `measure`. Another extension can declare that it needs this interface.

When both sides match and access is authorized, the actual connection between them is a **Bond**. A briefing extension could use that connection to get the counts without copying the implementation. You can change the algorithm later and keep existing callers working by preserving the contract.

## Why resource access is separate

The architecture distinguishes who provides a capability from which resources it can use. These are called software virtualization and environment virtualization. You can change either independently.

A new counting algorithm needs no extra file access. To remember a display preference, request only the extension’s own storage. Other files in the workspace stay outside that grant.

See the [Seed · Growth · Tree repository](https://github.com/isJDongYa/seed-growth-tree) for the full design. The [architecture overview](https://github.com/isJDongYa/seed-growth-tree/blob/main/01-architecture.md) diagrams the relationships. [Growth, Trait and Bond](https://github.com/isJDongYa/seed-growth-tree/blob/main/03-growth-trait-bond.md) explains how to compose and replace implementations.

## Choose a path to practice

- **Write an extension yourself.** Check the [project structure and runtime](structure.md), then [build your first Growth](../growth/first.md).
- **Add a capability through chat.** [Create an extension with an agent](../growth/create.md). The generated project works for the later exercises too.
- **Change Mokrew itself.** Find the source directories in [Project structure](structure.md) and [build the full app](build.md).
