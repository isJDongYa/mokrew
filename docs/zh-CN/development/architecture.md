# 架构与项目结构

墨伴将 [Seed · Growth · Tree 架构](https://github.com/isJDongYa/seed-growth-tree)用于桌面、Web 和终端共同使用的工作空间。完整定义由架构仓库维护，本页说明如何在墨伴源码中定位对应实现。

## 从启动到运行

**Seed** 负责启动与授权。**Growth** 组件通过 **Trait** 声明自己提供和需要的能力。经过核验与授权，兼容的能力通过 **Bond** 建立联结。**Tree** 管理运行中的组合及其生命周期。

## 定位源码

| 关注点 | 阅读入口 |
| --- | --- |
| 组合与生命周期 | `tree.json`、`packages/seed`、`packages/tree` |
| 契约与扩展 | `packages/trait`、`packages/contracts`、`packages/growth` |
| 桌面与 Web | `packages/growth.desktop`、`packages/growth.web` |
| 系统终端 | `packages/growth.cli`、`packages/growth.tui` |
| 办公编辑 | `packages/document` 和 `packages/growth.document.*` 系列包 |
| 行为验证 | `tests` |

追踪现有能力时，先阅读组件声明，再查找它公开的 Trait 和调用方。添加新能力可以从[第三方 Growth](../growth/create.md) 开始。

## 设计文档

详细定义见[架构总览](https://github.com/isJDongYa/seed-growth-tree/blob/main/01-architecture.md)、[Growth、Trait 与 Bond](https://github.com/isJDongYa/seed-growth-tree/blob/main/03-growth-trait-bond.md) 和 [Tree 生命周期](https://github.com/isJDongYa/seed-growth-tree/blob/main/04-tree-lifecycle.md)。
