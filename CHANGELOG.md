# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- `@kwebdoc/core` 0.1.0：框架无关编辑器内核（实例工厂、状态订阅、命令分发、事件、i18n、菜单注册表、docx 导入导出）。
- `@kwebdoc/vue` 0.1.0：Vue 3 编辑器 UI，9 个注入式组件，`KwebDocEditor` 根组件。
- `@kwebdoc/react` 0.1.0：原生 React UI（React 18+），`forwardRef` 暴露命令式句柄，StrictMode 安全。

### Changed

- 旧单体 demo 收拢为 `apps/demo-vue`（仓库根）与 `apps/demo-react`；旧路径保留 re-export 兼容层。

## [0.1.0] - 2026-11-28

- 首次按 npm workspace 拆分三个包，完成阶段 0～4 改造。
- 样式、类型声明、图标字体随包发布；CI 与 changesets 配置就绪。
