# myTodo

[![Windows CI][ci-badge]][ci]
[![Rust 2021][rust-badge]](desktop/Cargo.toml)
[![Tauri 2][tauri-badge]](desktop/tauri.conf.json)
[![Vue 3][vue-badge]](package.json)
[![AGPL-3.0][license-badge]](LICENSE)

myTodo 是 Windows 上的 Microsoft To Do 增强客户端。可以离线管理任务，也可以登录微软账号直接双向同步，无需自建服务器。

## 功能

- **任务管理** 支持起止日期、提醒、重复规则、步骤备注和附件。
- **永久离线** 无需登录。可一键导入已记住账号的本机缓存，离线副本不会上传到微软。
- **多账号同步** 各账号独立存储。首次拉取后按增量同步，遇到冲突时可选择保留的版本。

分组、清单排序和“我的一天”依赖微软非公开接口，部分账号不可用。详见[同步与冲突处理](docs/sync.md)。

## 快速开始

在 Windows 上安装 Node.js 22.13+、Rust stable、MSVC 构建工具和 WebView2。将 [rust-desktop 1.4.0 源码][runtime] 解压到项目旁的 `../lib/rust-desktop`，确保该目录下有 `Cargo.toml`。

在 myTodo 根目录运行以下命令。

```powershell
.\build.ps1
.\target\release\myTodo.exe
```

首次启动可直接选择永久离线模式。自行构建的客户端要启用微软登录，请先[配置微软应用](docs/accounts.md#微软登录)。

## 更多文档

[账号与数据](docs/accounts.md) · [开发与自动化测试](CONTRIBUTING.md) · [许可证](LICENSE)

[ci-badge]: https://github.com/axdhy/myTodo/actions/workflows/ci.yml/badge.svg?branch=main
[ci]: https://github.com/axdhy/myTodo/actions/workflows/ci.yml
[rust-badge]: https://img.shields.io/badge/Rust-2021-93450a?logo=rust
[tauri-badge]: https://img.shields.io/badge/Tauri-2-24c8db?logo=tauri
[vue-badge]: https://img.shields.io/badge/Vue-3-35495e?logo=vuedotjs
[license-badge]: https://img.shields.io/badge/license-AGPL--3.0-39764d
[runtime]: https://github.com/axdhy/rust-desktop/archive/5df24e7c9908ffcbad2addc6ba935eef7ba5a186.zip
