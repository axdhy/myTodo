# 开发与测试

先完成[源码构建](README.md#快速开始)。

## 本地开发

调试版运行 `.\build.ps1 -Profile debug`，启动 `.\target\debug\myTodo.exe`。两个目录存放可运行的成品，Cargo 编译缓存保留在 `desktop/target`。

`npm run dev` 只预览本机界面。微软登录和网络请求依赖桌面运行时。

## 验证

支持本地自动化测试。在项目根目录运行以下命令，无需登录微软账号。

| 命令 | 验证范围 |
| --- | --- |
| `npm run test:cdp` | Windows Debug 客户端启动检查，自动执行内嵌 CDP 脚本，运行前先退出客户端 |
| `npm test` | 任务、重复规则、离线隔离、模拟微软同步与冲突处理 |
| `npm run build` | TypeScript 类型检查和前端生产构建 |
| `cargo test --release --locked --manifest-path desktop/Cargo.toml` | 桌面窗口、授权回调、凭据管理与 Graph 请求限制 |

## Debug 配置

Windows Debug 默认显示红底白 D 包角。运行 `cargo build --locked --manifest-path desktop/Cargo.toml --features hide-debug-corner` 可隐藏包角。Release 始终使用原图标。

Windows Debug 启动即开放本机 CDP，默认地址为 http://127.0.0.1:9222/json/list ，占用时请核对 WebView2 进程实际监听的端口。本机程序可通过该接口操作客户端，仅在可信环境使用。Release 不编入该调试入口。

可在启动前通过 PowerShell 设置 `$env:RUST_DESKTOP_CDP_PORT = "9527"`，重启 Debug 客户端生效。也可在创建首个窗口前调用 `DesktopConfig::cdp_port(std::num::NonZeroU16::new(9527).unwrap())`，有效环境变量优先。端口范围为 1–65535，默认 9222。端口被占用时依次尝试后续最多 100 个端口，不超过 65535。

## 真实账号验收

先从托盘退出客户端。要验证真实账号，先在默认清单中准备标题以 `myTodo ` 开头的唯一测试任务，只保留一个已完成步骤。设置环境变量 `MYTODO_PROBE_TASK` 和 `MYTODO_PROBE_STEP` 为对应名称，再运行 `npm run test:cdp -- -Live`。该命令会临时改名、同步、回读微软数据、恢复原名并重启核验。只检查本地保存结果可用 `-RecheckOnly`。常规发布构建不启用 CDP 测试入口。

真实账号上线前请在专用测试列表中验证两端分别新增、编辑、完成与删除，再核对附件、步骤备注、分组、“我的一天”和冲突处理。不同账号类型需分别验收。

## 提交与发布

通过 PR 向 main 或 feature* 分支提交修改。[Windows CI](.github/workflows/ci.yml) 使用固定版本的公共库，运行前端与 Rust 检查，不使用个人账号。升级公共库时同步更新工作流中的提交和首页下载链接。

发布时请勿携带本机配置、数据库、日志、导出文件或历史备份。
