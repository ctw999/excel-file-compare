# 业务单元数据比对工具

基于 Tauri 2 + Vue 3 + Element Plus + Rust 复刻原 Python/tkinter 工具。

## 功能

- 选择填报数据源与系统数据源 Excel 文件。
- 配置两份数据源起始行、输出目录和列映射。
- 按业务单元名称匹配填报行与系统行。
- 通过系统上级编码列反查系统编码列对应名称，再与填报上级业务单元名称比对。
- 输出 `业务单元数据比对结果.xlsx`，包含一致、不一致、无法匹配三类颜色标注。

## 开发运行

```bash
npm install
npm run tauri -- dev
```

## 构建检查

```bash
npm run build
cd src-tauri && cargo test
npm run tauri -- build --no-bundle
```

## macOS 打包

```bash
npm run package:mac
```

Universal 安装包位置：

```text
src-tauri/target/universal-apple-darwin/release/bundle/dmg/业务单元数据比对工具_0.1.0_universal.dmg
```

## Windows 打包

在 Windows 机器上安装 Node.js、Rust 和 WebView2 后执行：

```powershell
npm run package:win
```

Windows 安装包位置：

```text
src-tauri\target\release\bundle
```

在 macOS 上交叉打 Windows NSIS 安装包时，需要先安装 `cargo-xwin`、`nsis` 和 `llvm`，然后执行：

```bash
npm run package:win:cross
```

交叉打包产物位置：

```text
src-tauri/target/x86_64-pc-windows-msvc/release/bundle/nsis
```

## 无打包构建产物

```text
src-tauri/target/release/pzm-pool
```
